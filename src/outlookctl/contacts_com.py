"""
Contacts (ContactItem) over COM: list, show, create and update, including Notes.

Notes are the contact's body. They are not used for addressing, so a value kept
there (e.g. an archive-only email) never shows in autocomplete or the address
book, unlike Email 2 / Email 3.
"""

from typing import Optional

from .outlook_com import (
    OL_FOLDER_CONTACTS,
    OutlookError,
    _iter_contacts_folders,
    _scope_hint,
    get_namespace,
    iter_com_collection,
)

OL_ITEM_CLASS_CONTACT = 40
OL_ITEM_TYPE_CONTACT = 2

# CLI/JSON field -> ContactItem property
FIELDS = {
    "name": "FullName",
    "email": "Email1Address",
    "email2": "Email2Address",
    "email3": "Email3Address",
    "company": "CompanyName",
    "job_title": "JobTitle",
    "mobile": "MobileTelephoneNumber",
    "business_phone": "BusinessTelephoneNumber",
    "notes": "Body",
}


class ContactNotFoundError(OutlookError):
    """Raised when no contact matches."""


def merge_notes(existing: str, append: str) -> str:
    """Append a line to notes, keeping what is there and skipping exact duplicates."""
    existing = (existing or "").rstrip()
    append = (append or "").strip()
    if not append:
        return existing
    lines = [line.strip() for line in existing.splitlines()]
    if append in lines:
        return existing
    return f"{existing}\r\n{append}" if existing else append


def contact_matches(contact: dict, name: Optional[str] = None, email: Optional[str] = None) -> bool:
    """Case-insensitive match on full name and/or any of the three email fields."""
    if name and (contact.get("name") or "").lower() != name.lower():
        return False
    if email:
        emails = {(contact.get(k) or "").lower() for k in ("email", "email2", "email3")}
        if email.lower() not in emails:
            return False
    return bool(name or email)


def _to_dict(item, store_name: str) -> dict:
    data = {"store": store_name}
    for key, prop in FIELDS.items():
        try:
            data[key] = str(getattr(item, prop) or "")
        except Exception:
            data[key] = ""
    data["entry_id"] = str(item.EntryID)
    return data


def _contact_items(folder):
    for item in iter_com_collection(folder.Items):
        try:
            if item.Class == OL_ITEM_CLASS_CONTACT:
                yield item
        except Exception:
            continue


def list_contacts(outlook_app, query: Optional[str] = None, store: Optional[str] = None,
                  all_stores: bool = False) -> list[dict]:
    """List contacts; ``query`` filters on name, emails, company and notes (substring)."""
    namespace = get_namespace(outlook_app)
    found = []
    for store_name, folder in _iter_contacts_folders(namespace, store, all_stores):
        for item in _contact_items(folder):
            data = _to_dict(item, store_name)
            if query and query.lower() not in " ".join(data.values()).lower():
                continue
            found.append(data)
    return found


def _find_contact(outlook_app, name: Optional[str], email: Optional[str],
                  store: Optional[str] = None, all_stores: bool = False):
    if not (name or email):
        raise ValueError("Give --name or --email to pick the contact.")
    namespace = get_namespace(outlook_app)
    matches = []
    for store_name, folder in _iter_contacts_folders(namespace, store, all_stores):
        for item in _contact_items(folder):
            if contact_matches(_to_dict(item, store_name), name, email):
                matches.append((item, store_name))
    if not matches:
        what = " / ".join(v for v in (name, email) if v)
        raise ContactNotFoundError(f"Contact not found: {what}{_scope_hint(all_stores, store)}")
    if len(matches) > 1:
        raise OutlookError(
            f"{len(matches)} contacts match; narrow it with both --name and --email, or --store."
        )
    return matches[0]


def get_contact(outlook_app, name=None, email=None, store=None, all_stores=False) -> dict:
    item, store_name = _find_contact(outlook_app, name, email, store, all_stores)
    return _to_dict(item, store_name)


def _apply(item, values: dict) -> None:
    for key, value in values.items():
        if value is not None:
            setattr(item, FIELDS[key], value)


def create_contact(outlook_app, values: dict, store: Optional[str] = None) -> dict:
    """
    Create a contact in the default Contacts folder (or the given store).

    Refuses when a contact with the same name or primary email already exists there.
    """
    if not values.get("name"):
        raise ValueError("--name is required to create a contact.")
    namespace = get_namespace(outlook_app)
    if store:
        folders = [f for _s, f in _iter_contacts_folders(namespace, store)]
        if not folders:
            raise OutlookError(f"Store not found or has no Contacts folder: {store}")
        folder = folders[0]
    else:
        folder = namespace.GetDefaultFolder(OL_FOLDER_CONTACTS)
    store_name = str(folder.Store.DisplayName)

    for item in _contact_items(folder):
        data = _to_dict(item, store_name)
        if contact_matches(data, name=values["name"]) or (
            values.get("email") and contact_matches(data, email=values["email"])
        ):
            raise OutlookError(
                f"Contact already exists on store '{store_name}': {data['name']} <{data['email']}>; "
                "use 'contacts update'."
            )
    try:
        item = folder.Items.Add(OL_ITEM_TYPE_CONTACT)
        _apply(item, values)
        item.Save()
    except Exception as e:
        raise OutlookError(f"Failed to create contact: {e}")
    return _to_dict(item, store_name)


def update_contact(outlook_app, name: Optional[str], email: Optional[str], values: dict,
                   append_notes: Optional[str] = None, store: Optional[str] = None,
                   all_stores: bool = False) -> tuple[dict, list[str]]:
    """Update the matching contact. Returns (contact, changed field names)."""
    item, store_name = _find_contact(outlook_app, name, email, store, all_stores)
    before = _to_dict(item, store_name)
    values = {k: v for k, v in values.items() if v is not None}
    if append_notes:
        values["notes"] = merge_notes(values.get("notes", before["notes"]), append_notes)
    changed = [k for k, v in values.items() if v != before[k]]
    if changed:
        _apply(item, {k: values[k] for k in changed})
        item.Save()
    return _to_dict(item, store_name), changed
