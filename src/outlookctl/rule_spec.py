"""
Pure helpers for Outlook rules (no COM): the JSON rule spec used by
``rules list/export/apply``, validation, and the apply plan.

A rule spec looks like::

    {
      "name": "GitHub CI",
      "enabled": true,
      "conditions": {"subject": ["Run failed"], "sender_address": ["notifications@github.com"]},
      "exceptions": {},
      "actions": {"move_to": "hoang.ho@tsp.com.vn/Inbox/Github/CI-Failures", "stop": true}
    }

Folder values are "<store display name>/<folder path>" (the same form as
``--folder by-path:...``), so an exported spec survives a mail server move:
folders are found again by path, not by an EntryID that no longer exists.
"""

from typing import Any

# spec key -> (Outlook RuleConditions property, value attribute or None for a flag)
CONDITIONS: dict[str, tuple[str, Any]] = {
    "subject": ("Subject", "Text"),
    "body": ("Body", "Text"),
    "body_or_subject": ("BodyOrSubject", "Text"),
    "message_header": ("MessageHeader", "Text"),
    "sender_address": ("SenderAddress", "Address"),
    "recipient_address": ("RecipientAddress", "Address"),
    "category": ("Category", "Categories"),
    "has_attachment": ("HasAttachment", None),
    "only_to_me": ("OnlyToMe", None),
    "to_me": ("ToMe", None),
}

# spec key -> (Outlook RuleActions property, value attribute or None for a flag)
ACTIONS: dict[str, tuple[str, Any]] = {
    "move_to": ("MoveToFolder", "Folder"),
    "copy_to": ("CopyToFolder", "Folder"),
    "category": ("AssignToCategory", "Categories"),
    "delete": ("Delete", None),
    "stop": ("Stop", None),
}

FOLDER_ACTIONS = ("move_to", "copy_to")

# Other enabled conditions/actions Outlook may report; listed as "unsupported"
# so the user knows a rule does more than the spec shows.
OTHER_CONDITIONS = (
    "From", "SentTo", "ToOrCc", "CC", "Importance", "Sensitivity", "Account",
    "FormName", "MeetingInviteOrUpdate", "NotTo", "OnLocalMachine",
    "OnOtherMachine", "SenderInAddressBook", "AnyCategory", "FromAnyRSSFeed",
    "FromRSSFeed",
)
OTHER_ACTIONS = (
    "DeletePermanently", "Forward", "ForwardAsAttachment", "Redirect", "CC",
    "ClearCategories", "MarkAsTask", "NewItemAlert", "PlaySound", "DesktopAlert",
    "NotifyRead", "NotifyDelivery",
)


def com_folder_path(folder_path: str) -> str:
    r"""``\\store\Inbox\Sub`` (Folder.FolderPath) -> ``store/Inbox/Sub``."""
    return "/".join(part for part in folder_path.strip("\\").split("\\") if part)


def _text_list(value: Any, where: str) -> list[str]:
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list) or not value or not all(isinstance(v, str) and v.strip() for v in value):
        raise ValueError(f"{where} must be a non-empty string or list of strings.")
    return [v.strip() for v in value]


def _normalize_block(block: Any, table: dict, where: str) -> dict:
    if block is None:
        return {}
    if not isinstance(block, dict):
        raise ValueError(f"{where} must be an object.")
    unknown = sorted(set(block) - set(table))
    if unknown:
        raise ValueError(f"{where}: unsupported key(s) {', '.join(unknown)}. Supported: {', '.join(table)}.")
    out: dict[str, Any] = {}
    for key, value in block.items():
        _prop, attr = table[key]
        if attr is None:
            if not isinstance(value, bool):
                raise ValueError(f"{where}.{key} must be true or false.")
            if value:
                out[key] = True
        elif key in FOLDER_ACTIONS:
            if not isinstance(value, str) or not value.strip("/ "):
                raise ValueError(f"{where}.{key} must be a folder path like 'store/Inbox/Sub'.")
            out[key] = value.strip("/ ")
        else:
            out[key] = _text_list(value, f"{where}.{key}")
    return out


def normalize_rule(spec: Any, index: int = 0) -> dict:
    """Validate one rule spec and return it in canonical form."""
    where = f"rules[{index}]"
    if not isinstance(spec, dict):
        raise ValueError(f"{where} must be an object.")
    name = spec.get("name")
    if not isinstance(name, str) or not name.strip():
        raise ValueError(f"{where}.name is required.")
    enabled = spec.get("enabled", True)
    if not isinstance(enabled, bool):
        raise ValueError(f"{where}.enabled must be true or false.")
    rule = {
        "name": name.strip(),
        "enabled": enabled,
        "conditions": _normalize_block(spec.get("conditions"), CONDITIONS, f"{where}.conditions"),
        "exceptions": _normalize_block(spec.get("exceptions"), CONDITIONS, f"{where}.exceptions"),
        "actions": _normalize_block(spec.get("actions"), ACTIONS, f"{where}.actions"),
    }
    if not rule["conditions"]:
        raise ValueError(f"{where} ('{rule['name']}') needs at least one condition.")
    if not rule["actions"]:
        raise ValueError(f"{where} ('{rule['name']}') needs at least one action.")
    return rule


def normalize_rule_file(data: Any) -> list[dict]:
    """Validate a rules file (``{"rules": [...]}`` or a bare list)."""
    rules = data.get("rules") if isinstance(data, dict) else data
    if not isinstance(rules, list) or not rules:
        raise ValueError("The rules file needs a non-empty 'rules' list.")
    normalized = [normalize_rule(spec, i) for i, spec in enumerate(rules)]
    names = [r["name"].lower() for r in normalized]
    dupes = sorted({n for n in names if names.count(n) > 1})
    if dupes:
        raise ValueError(f"Duplicate rule name(s) in file: {', '.join(dupes)}.")
    return normalized


def _comparable(rule: dict) -> dict:
    return {k: rule.get(k) for k in ("enabled", "conditions", "exceptions", "actions")}


def plan_rules(current: list[dict], desired: list[dict]) -> list[dict]:
    """
    Compare rules read from Outlook with the desired specs.

    Returns one entry per desired rule: ``{"name", "action", "changes"}`` where
    action is "create", "update" or "unchanged". Rules that exist in Outlook
    but not in the file are left alone (reported as "keep").
    """
    by_name = {r["name"].lower(): r for r in current}
    plan = []
    for want in desired:
        have = by_name.pop(want["name"].lower(), None)
        if have is None:
            plan.append({"name": want["name"], "action": "create", "changes": sorted(_comparable(want))})
            continue
        changes = [k for k, v in _comparable(want).items() if _comparable(have)[k] != v]
        if have.get("unsupported"):
            changes.append("unsupported parts kept: " + ", ".join(have["unsupported"]))
        plan.append({
            "name": want["name"],
            "action": "update" if any(not c.startswith("unsupported") for c in changes) else "unchanged",
            "changes": changes,
        })
    for leftover in by_name.values():
        plan.append({"name": leftover["name"], "action": "keep", "changes": []})
    return plan


def rule_problems(rule: dict) -> list[str]:
    """Problems that stop a rule from working, e.g. a move target that no longer exists."""
    problems = []
    for key in FOLDER_ACTIONS:
        if key in rule.get("actions", {}) and rule["actions"][key] is None:
            problems.append(f"{key}: target folder no longer exists")
    return problems
