"""
Outlook rules over COM: read, apply a JSON spec, enable/disable and run.

Outlook keeps client rules in the default store of the session (the data file
that holds the default Inbox); ``Store.GetRules`` fails on other stores.
"""

from typing import Any, Optional

from .outlook_com import (
    FolderNotFoundError,
    OutlookError,
    get_folder_by_path,
    get_namespace,
    iter_com_collection,
)
from .rule_spec import (
    ACTIONS,
    CONDITIONS,
    FOLDER_ACTIONS,
    OTHER_ACTIONS,
    OTHER_CONDITIONS,
    com_folder_path,
    plan_rules,
    rule_problems,
)

OL_RULE_RECEIVE = 0
OL_RULE_EXECUTE_ALL_MESSAGES = 0


class RuleNotFoundError(OutlookError):
    """Raised when no rule has the given name."""


def _store(namespace, store_name: Optional[str]):
    if store_name is None:
        return namespace.DefaultStore
    for store in iter_com_collection(namespace.Stores):
        if str(store.DisplayName).lower() == store_name.lower():
            return store
    raise FolderNotFoundError(f"Store not found: {store_name}")


def _get_rules(store):
    try:
        return store.GetRules()
    except Exception as e:
        raise OutlookError(
            f"Store '{store.DisplayName}' does not support rules ({e}). Outlook keeps rules "
            "in the default data file; pass --store with that file's name or change the default."
        )


def _read_block(container, table: dict, others: tuple) -> tuple[dict, list[str]]:
    values: dict[str, Any] = {}
    for key, (prop, attr) in table.items():
        try:
            obj = getattr(container, prop)
            if not obj.Enabled:
                continue
        except Exception:
            continue
        if attr is None:
            values[key] = True
        elif key in FOLDER_ACTIONS:
            try:
                folder = obj.Folder
                values[key] = com_folder_path(str(folder.FolderPath)) if folder is not None else None
            except Exception:
                values[key] = None
        else:
            raw = getattr(obj, attr)
            values[key] = [str(v) for v in (raw if isinstance(raw, (list, tuple)) else [raw]) if v]
    unsupported = []
    for prop in others:
        try:
            if getattr(container, prop).Enabled:
                unsupported.append(prop)
        except Exception:
            continue
    return values, unsupported


def rule_to_dict(rule) -> dict:
    conditions, unsup_c = _read_block(rule.Conditions, CONDITIONS, OTHER_CONDITIONS)
    exceptions, unsup_e = _read_block(rule.Exceptions, CONDITIONS, OTHER_CONDITIONS)
    actions, unsup_a = _read_block(rule.Actions, ACTIONS, OTHER_ACTIONS)
    data = {
        "name": str(rule.Name),
        "enabled": bool(rule.Enabled),
        "order": int(rule.ExecutionOrder),
        "local": bool(rule.IsLocalRule),
        "conditions": conditions,
        "exceptions": exceptions,
        "actions": actions,
    }
    unsupported = [f"condition:{p}" for p in unsup_c] + [f"exception:{p}" for p in unsup_e] + [f"action:{p}" for p in unsup_a]
    if unsupported:
        data["unsupported"] = unsupported
    data["problems"] = rule_problems(data)
    return data


def list_rules(outlook_app, store_name: Optional[str] = None) -> tuple[str, list[dict]]:
    """(store display name, rules in execution order)."""
    store = _store(get_namespace(outlook_app), store_name)
    rules = _get_rules(store)
    items = [rule_to_dict(r) for r in iter_com_collection(rules)]
    items.sort(key=lambda r: r["order"])
    return str(store.DisplayName), items


def _find_rule(rules, name: str):
    for rule in iter_com_collection(rules):
        if str(rule.Name).lower() == name.lower():
            return rule
    raise RuleNotFoundError(f"Rule not found: {name}")


def _set_object_property(obj, name: str, value) -> None:
    """
    Assign a COM object to an object-valued property (e.g. MoveToFolder.Folder).

    pywin32's late-bound setattr uses DISPATCH_PROPERTYPUT; Outlook needs
    PROPERTYPUTREF for object properties and silently ignores the plain put,
    leaving Folder = None and making Rules.Save fail with "invalid actions".
    """
    import pythoncom

    dispid = obj._oleobj_.GetIDsOfNames(name)
    obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUTREF, False, value._oleobj_)


def _write_block(container, table: dict, values: dict, folders: dict) -> None:
    for key, (prop, attr) in table.items():
        try:
            obj = getattr(container, prop)
        except Exception:
            continue
        if key not in values:
            if obj.Enabled:
                obj.Enabled = False
            continue
        if key in FOLDER_ACTIONS:
            _set_object_property(obj, attr, folders[values[key]])
        elif attr is not None:
            setattr(obj, attr, tuple(values[key]))
        obj.Enabled = True


def _resolve_folders(outlook_app, desired: list[dict]) -> tuple[dict, list[str]]:
    folders, missing = {}, []
    for rule in desired:
        for key in FOLDER_ACTIONS:
            path = rule["actions"].get(key)
            if path and path not in folders:
                try:
                    folders[path] = get_folder_by_path(outlook_app, path)
                except FolderNotFoundError:
                    missing.append(path)
    return folders, sorted(set(missing))


def apply_rules(outlook_app, desired: list[dict], store_name: Optional[str] = None, confirm: bool = False) -> dict:
    """
    Create or update rules (matched by name, case-insensitive) from specs.

    Without ``confirm`` nothing is written; the plan is returned. Rules not in
    ``desired`` are left untouched. Rule order follows the file order, placed
    before the rules the file does not mention.
    """
    store = _store(get_namespace(outlook_app), store_name)
    rules = _get_rules(store)
    current = [rule_to_dict(r) for r in iter_com_collection(rules)]
    plan = plan_rules(current, desired)
    folders, missing = _resolve_folders(outlook_app, desired)
    result = {"store": str(store.DisplayName), "plan": plan, "missing_folders": missing, "applied": False}
    if missing:
        result["error"] = "Some target folders do not exist; create them first (nothing was changed)."
        return result
    if not confirm:
        return result

    for order, want in enumerate(desired, start=1):
        try:
            rule = _find_rule(rules, want["name"])
        except RuleNotFoundError:
            rule = rules.Create(want["name"], OL_RULE_RECEIVE)
        _write_block(rule.Conditions, CONDITIONS, want["conditions"], folders)
        _write_block(rule.Exceptions, CONDITIONS, want["exceptions"], folders)
        _write_block(rule.Actions, ACTIONS, want["actions"], folders)
        rule.Enabled = want["enabled"]
        rule.ExecutionOrder = order
    rules.Save(False)
    result["applied"] = True
    return result


def set_rule_enabled(outlook_app, name: str, enabled: bool, store_name: Optional[str] = None) -> dict:
    store = _store(get_namespace(outlook_app), store_name)
    rules = _get_rules(store)
    rule = _find_rule(rules, name)
    rule.Enabled = enabled
    rules.Save(False)
    return rule_to_dict(rule)


def run_rule(outlook_app, name: str, folder, include_subfolders: bool = False, store_name: Optional[str] = None) -> dict:
    """Run a rule now on the messages already in ``folder``."""
    store = _store(get_namespace(outlook_app), store_name)
    rule = _find_rule(_get_rules(store), name)
    before = int(folder.Items.Count)
    rule.Execute(False, folder, include_subfolders, OL_RULE_EXECUTE_ALL_MESSAGES)
    return {"rule": str(rule.Name), "folder": com_folder_path(str(folder.FolderPath)),
            "items_before": before, "items_after": int(folder.Items.Count)}
