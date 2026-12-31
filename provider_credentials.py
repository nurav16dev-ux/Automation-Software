import os
import re
import shutil
import tempfile
import threading
from pathlib import Path
from typing import Mapping, Sequence, TypedDict

from dotenv import dotenv_values, set_key


_PROVIDERS = {
    "mrobo": ("MROBO", 30, "MROBOTICS"),
    "realrobo": ("RealROBO", 30, "ACCOUNT"),
    "apis": ("APIS", 99, "APIS"),  # 01-35 built in, 36-99 for IDs added in Settings
}
# One APIS block in Settings; each row is one API portal login.
# Row number -> (portal name shown in Settings, .env key prefix).
_API_PORTAL_SLOTS = {
    "01": ("MU Airtel Kohinoor Kalyani", "KOHINOOR_01"),
    "02": ("NE Airtel A2Z SB Multi", "A2Z_01"),
    "03": ("PB Airtel Instant Ridhi", "INSTANT_01"),
    "04": ("PB Airtel RRR", "RRRECHARGE_01"),
    "05": ("Roam Airtel Nexora Livelong Digital New", "NEXORA_01"),
    # The login saved as RPEE_01 is the Zaman Telecom ID (its data has every operator) and
    # RPEE_02 is AXOM_922 (Airtel only), so the names follow the logins.
    "06": ("Roam All Rechargepee Zaman Telecom", "RPEE_01"),
    "07": ("Roam Airtel Rechargepee AXOM_922", "RPEE_02"),
    "08": ("Roam Airtels Allbill Vendolite New_55", "ALLBILLS_01"),
    "09": ("Roam All Allbill Ligiotec_9513", "ALLBILLS_02"),
    "10": ("Roam All Bansal", "NEWBANSAL_01"),
    # "11" (a second Bansal ID) was removed: Bansal has one ID.
    "12": ("Roam All Digitalbiz Teknova Services", "DIGITALBIZ_01"),
    "13": ("Roam All KAI", "KAI_01"),
    "14": ("Roam All Marval Nixo New", "MARVALPAY_01"),
    "15": ("Roam All Mrecharge Manchanda", "MRECHARGE_01"),
    "16": ("Roam All O2pay", "O2PAY_01"),
    "17": ("Roam All RDP Pakhi New", "RDP_01"),
    "18": ("Roam All RDP Pakhi New II", "RDP_02"),
    "19": ("Roam All Rech I Erech", "REX_01"),
    "20": ("Roam All Rech II Erech", "REX_02"),
    "21": ("Roam All Rech III Erech", "REX_03"),
    "22": ("ROAM All Rechargepay Swamiraj", "RPAY_01"),
    "23": ("Roam All Ye-Pe New", "YEPE_01"),
    "24": ("Roam Jio AOP SR Comm New", "ALLINONE_01"),
    "25": ("Roam VI Ambika", "AMBIKA_01"),
    "26": ("Roam VI Friends MJ", "FRIENDS_01"),
    "27": ("UPE Airtel Brothers SP CO", "BROTHER_01"),
    "28": ("UPE Airtel Goyal Multi", "GOYALPAY_01"),
    "29": ("UPW Airtel YTC Shri Ram", "YTCPAY_01"),
    "30": ("Roam All JRI", "JRI_01"),
    "31": ("Roam All JRI New", "JRI_02"),
    "32": ("Roam VI Allbill Hado_1213", "ALLBILLS_03"),
    "33": ("Roam Jio Allbill Vendolite New_22", "ALLBILLS_04"),
    "34": ("Utility Marval Nixo New", "MARVALPAY_02"),
    "35": ("Roam All ProRecharge", "PRORECHARGE_01"),
}
# The API (portal) each APIs row belongs to, shown as a heading over its IDs.
_API_PORTAL_GROUPS = {
    "KOHINOOR": "Kohinoor", "A2Z": "A2Z", "INSTANT": "Instant Recharge", "RRRECHARGE": "RRR Recharge",
    "NEXORA": "Nexora", "RPEE": "Rechargepee", "ALLBILLS": "Allbill", "NEWBANSAL": "Bansal",
    "DIGITALBIZ": "Digitalbiz", "KAI": "KAI", "MARVALPAY": "Marval Nixo", "MRECHARGE": "Mrecharge",
    "O2PAY": "O2pay", "RDP": "RDP Pakhi", "REX": "Recharge Exchange (Erech)", "RPAY": "Rechargepay",
    "YEPE": "Ye-Pe", "ALLINONE": "All In One (AOP SR Comm)", "AMBIKA": "Ambika", "FRIENDS": "Friends",
    "BROTHER": "Brothers", "GOYALPAY": "Goyal", "SANJOGPAY": "SanjogPay", "YTCPAY": "YTC", "JRI": "JRI", "PRORECHARGE": "ProRecharge",
}
# IDs added from Settings are rows 36-99. Each one is kept in .env as
#   APIS_<row>_SLOT="ALLBILLS_05"   (the API and its next ID number)
#   APIS_<row>_NAME="Roam All Allbill New"
# plus the usual ALLBILLS_05_USERNAME / ALLBILLS_05_PASSWORD.
FIRST_ADDED_API_ROW = 36
_ADDED_SLOT_PATTERN = re.compile(r"^([A-Z0-9]+)_(\d{2})$")
_credentials_lock = threading.RLock()


def _added_api_slots(values: Mapping[str, str | None]) -> dict[str, tuple[str, str]]:
    slots = {}
    for number in range(FIRST_ADDED_API_ROW, 100):
        row = f"{number:02d}"
        slot = (values.get(f"APIS_{row}_SLOT") or "").strip().upper()
        name = (values.get(f"APIS_{row}_NAME") or "").strip()
        match = _ADDED_SLOT_PATTERN.match(slot)
        if match and match.group(1) in _API_PORTAL_GROUPS and name:
            slots[row] = (name, slot)
    return slots


def api_portal_slots(values: Mapping[str, str | None] | None = None) -> dict[str, tuple[str, str]]:
    """Every APIs row: the built-in ones plus IDs added in Settings."""
    slots = dict(_API_PORTAL_SLOTS)
    if values is not None:
        # A built-in ID renamed in Settings keeps its slot; only the name changes.
        for row, (name, slot) in _API_PORTAL_SLOTS.items():
            renamed = " ".join((values.get(f"APIS_{row}_NAME") or "").split())
            if renamed:
                slots[row] = (renamed, slot)
        slots.update(_added_api_slots(values))
    return slots


# Deleting an APIs ID first moves it to the Archive (login kept, not downloaded):
#   APIS_<row>_STATE="archived"
# Deleting it from the Archive removes it for good: an added ID's keys are cleared;
# a built-in row's login is cleared and it is marked APIS_<row>_STATE="deleted".
def api_row_state(values: Mapping[str, str | None], row: str) -> str:
    state = (values.get(f"APIS_{row}_STATE") or "").strip().lower()
    return state if state in ("archived", "deleted", "inactive") else "active"


def inactive_api_slots(values: Mapping[str, str | None]) -> set[str]:
    """'RDP_02' etc. for archived or deleted rows: these are not downloaded."""
    return {slot for row, (_, slot) in api_portal_slots(values).items()
            if api_row_state(values, row) != "active"}


def api_groups() -> list[dict[str, str]]:
    return sorted(({"id": prefix, "label": label} for prefix, label in _API_PORTAL_GROUPS.items()),
                  key=lambda group: group["label"].lower())


class ProviderAccountStatus(TypedDict, total=False):
    account_id: str
    name: str
    username: str
    password_configured: bool


class ProviderStatus(TypedDict):
    id: str
    label: str
    accounts: list[ProviderAccountStatus]


class ProviderCredentialsResponse(TypedDict):
    providers: list[ProviderStatus]


def read_provider_credentials(env_file: Path) -> ProviderCredentialsResponse:
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")

    with _credentials_lock:
        values = dotenv_values(env_file)

    slots = api_portal_slots(values)
    providers = []
    for provider_id, (label, account_count, key_prefix) in _PROVIDERS.items():
        accounts = []
        for number in range(1, account_count + 1):
            account_id = f"{number:02d}"
            if key_prefix == "APIS" and (
                account_id not in slots or api_row_state(values, account_id) == "deleted"
            ):
                continue  # a removed, deleted or unused API row
            username_key, password_key = _credential_keys(key_prefix, account_id, slots)
            account = {
                "account_id": account_id,
                "username": (values.get(username_key) or "").strip(),
                "password_configured": bool(
                    (values.get(password_key) or "").strip()
                ),
            }
            if key_prefix == "APIS":
                account["name"] = slots[account_id][0]
                prefix = slots[account_id][1].rsplit("_", 1)[0]
                account["group"] = _API_PORTAL_GROUPS.get(prefix, prefix.title())
                account["added"] = account_id not in _API_PORTAL_SLOTS
                account["state"] = api_row_state(values, account_id)
            accounts.append(account)
        provider = {"id": provider_id, "label": label, "accounts": accounts}
        if key_prefix == "APIS":
            provider["groups"] = api_groups()
        providers.append(provider)

    return {"providers": providers}


def save_provider_credentials(
    env_file: Path, provider_id: str, account_updates: Sequence[Mapping[str, str]]
) -> None:
    if provider_id not in _PROVIDERS:
        raise ValueError("Unknown provider.")
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")
    if not account_updates:
        raise ValueError("Enter at least one account username or password.")

    _, account_count, key_prefix = _PROVIDERS[provider_id]
    valid_account_ids = {f"{number:02d}" for number in range(1, account_count + 1)}

    with _credentials_lock:
        values = dotenv_values(env_file)
        slots = api_portal_slots(values)
        if key_prefix == "APIS":
            valid_account_ids &= {row for row in slots if api_row_state(values, row) != "deleted"}
        final_values = {
            key: (value or "").strip() for key, value in values.items()
        }
        updates = {}
        seen_account_ids = set()

        for account in account_updates:
            account_id = account.get("account_id", "")
            if account_id not in valid_account_ids:
                raise ValueError("An account identifier is invalid.")
            if account_id in seen_account_ids:
                raise ValueError("An account was submitted more than once.")
            seen_account_ids.add(account_id)

            username_key, password_key = _credential_keys(key_prefix, account_id, slots)
            username = _clean_value(account.get("username", ""), "username")
            password = _clean_value(account.get("password", ""), "password")
            current_username = final_values.get(username_key, "")
            current_password = final_values.get(password_key, "")
            final_username = username or current_username
            final_password = password or current_password

            if username:
                updates[username_key] = username
                final_values[username_key] = username
            if password:
                updates[password_key] = password
                final_values[password_key] = password

            if bool(final_username) != bool(final_password):
                raise ValueError(
                    f"Account {account_id} must have both a username and password."
                )

        configured_accounts = 0
        for number in range(1, account_count + 1):
            account_id = f"{number:02d}"
            username_key, password_key = _credential_keys(
                key_prefix, account_id, slots
            )
            has_username = bool(final_values.get(username_key))
            has_password = bool(final_values.get(password_key))
            if has_username != has_password:
                raise ValueError(
                    f"Account {account_id} must have both a username and password."
                )
            if has_username:
                configured_accounts += 1

        if not configured_accounts:
            raise ValueError("At least one account must remain configured.")

        if not updates:
            raise ValueError("Enter at least one account username or password.")

        _write_updates_atomically(env_file, updates)


def delete_provider_account(
    env_file: Path, provider_id: str, account_id: str
) -> None:
    if provider_id not in _PROVIDERS:
        raise ValueError("Unknown provider.")
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")

    _, account_count, key_prefix = _PROVIDERS[provider_id]
    valid_account_ids = {f"{number:02d}" for number in range(1, account_count + 1)}

    with _credentials_lock:
        values = dotenv_values(env_file)
        slots = api_portal_slots(values)
        if key_prefix == "APIS":
            valid_account_ids &= {row for row in slots if api_row_state(values, row) != "deleted"}
        if account_id not in valid_account_ids:
            raise ValueError("An account identifier is invalid.")
        if key_prefix == "APIS" and api_row_state(values, account_id) != "archived":
            raise ValueError("Move this ID to the Archive first; delete it from there.")
        remaining_accounts = 0
        for number in range(1, account_count + 1):
            other_id = f"{number:02d}"
            if other_id == account_id:
                continue
            username_key, password_key = _credential_keys(key_prefix, other_id, slots)
            has_username = bool((values.get(username_key) or "").strip())
            has_password = bool((values.get(password_key) or "").strip())
            if has_username != has_password:
                raise ValueError(
                    f"Account {other_id} must have both a username and password."
                )
            if has_username:
                remaining_accounts += 1

        if not remaining_accounts:
            raise ValueError("At least one account must remain configured.")

        username_key, password_key = _credential_keys(key_prefix, account_id, slots)
        updates = {username_key: "", password_key: ""}
        if key_prefix == "APIS" and account_id not in _API_PORTAL_SLOTS:
            # An ID added in Settings goes away completely.
            updates[f"APIS_{account_id}_SLOT"] = ""
            updates[f"APIS_{account_id}_NAME"] = ""
            updates[f"APIS_{account_id}_STATE"] = ""
        elif key_prefix == "APIS":
            updates[f"APIS_{account_id}_STATE"] = "deleted"
        _write_updates_atomically(env_file, updates)


def reveal_provider_password(env_file: Path, provider_id: str, account_id: str) -> str:
    """One saved password, for the eye button in Settings (asked for one at a time)."""
    if provider_id not in _PROVIDERS:
        raise ValueError("Unknown provider.")
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")
    _, account_count, key_prefix = _PROVIDERS[provider_id]
    if account_id not in {f"{number:02d}" for number in range(1, account_count + 1)}:
        raise ValueError("An account identifier is invalid.")
    with _credentials_lock:
        values = dotenv_values(env_file)
        slots = api_portal_slots(values)
        if key_prefix == "APIS" and (account_id not in slots or api_row_state(values, account_id) == "deleted"):
            raise ValueError("An account identifier is invalid.")
        _, password_key = _credential_keys(key_prefix, account_id, slots)
        return (values.get(password_key) or "").strip()


def set_api_slot_active(env_file: Path, slot: str, active: bool) -> str:
    """APIs page Active / Inactive switch for one ID ('RDP_02'). Inactive IDs keep
    their login but are not downloaded. Returns the ID's name."""
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")
    with _credentials_lock:
        values = dotenv_values(env_file)
        row = next((row for row, (_, value) in api_portal_slots(values).items() if value == slot), "")
        state = api_row_state(values, row) if row else "deleted"
        if state not in ("active", "inactive"):
            raise ValueError("This ID is archived or deleted. Restore it in Settings first.")
        _write_updates_atomically(env_file, {f"APIS_{row}_STATE": "" if active else "inactive"})
        return api_portal_slots(values)[row][0]


def set_api_account_archived(env_file: Path, account_id: str, archived: bool) -> str:
    """Move an APIs ID to the Archive (archived=True) or restore it. Its login is
    kept either way. Returns the ID's name."""
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")
    with _credentials_lock:
        values = dotenv_values(env_file)
        slots = api_portal_slots(values)
        state = api_row_state(values, account_id) if account_id in slots else "deleted"
        if state == "deleted":
            raise ValueError("An account identifier is invalid.")
        if archived and state == "archived":
            raise ValueError("This ID is already in the Archive.")
        if not archived and state != "archived":
            raise ValueError("This ID is not in the Archive.")
        _write_updates_atomically(
            env_file, {f"APIS_{account_id}_STATE": "archived" if archived else ""}
        )
        return slots[account_id][0]


def add_api_account(
    env_file: Path, group: str, name: str, username: str, password: str
) -> dict[str, str]:
    """Add one more ID to an API: it gets the next free row (35-99) and the
    API's next ID number, so the downloader picks it up like the others."""
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")
    group = (group or "").strip().upper()
    if group not in _API_PORTAL_GROUPS:
        raise ValueError("Choose which API this ID belongs to.")
    name = " ".join(_clean_value(name, "name").split())
    username = _clean_value(username, "username")
    password = _clean_value(password, "password")
    if not name:
        raise ValueError("Enter a name for the new ID.")
    if len(name) > 60:
        raise ValueError("Keep the ID name to 60 characters or fewer.")
    if not username or not password:
        raise ValueError("Enter both a username and password for the new ID.")

    with _credentials_lock:
        values = dotenv_values(env_file)
        slots = api_portal_slots(values)
        if any(existing.lower() == name.lower() for row, (existing, _) in slots.items()
               if api_row_state(values, row) != "deleted"):
            raise ValueError("Another API ID already has that name.")
        row = next((f"{number:02d}" for number in range(FIRST_ADDED_API_ROW, 100)
                    if f"{number:02d}" not in slots
                    and not (values.get(f"APIS_{number:02d}_SLOT") or "").strip()
                    and not (values.get(f"APIS_{number:02d}_STATE") or "").strip()), "")
        if not row:
            raise ValueError("No more API IDs can be added.")
        # Next ID number for this API, skipping any number already used in .env.
        used = {int(slot.rsplit("_", 1)[1]) for _, slot in slots.values()
                if slot.rsplit("_", 1)[0] == group}
        used |= {int(match.group(1)) for key, value in values.items()
                 if (value or "").strip()
                 for match in [re.match(rf"^{group}_(\d{{2}})_(?:USERNAME|PASSWORD)$", key)] if match}
        number = next((n for n in range(1, 100) if n not in used), 0)
        if not number:
            raise ValueError("This API has no free ID numbers left.")
        slot = f"{group}_{number:02d}"
        _write_updates_atomically(env_file, {
            f"APIS_{row}_SLOT": slot,
            f"APIS_{row}_NAME": name,
            f"{slot}_USERNAME": username,
            f"{slot}_PASSWORD": password,
        })
    return {"account_id": row, "slot": slot, "name": name}


def rename_api_account(env_file: Path, account_id: str, name: str) -> dict[str, str]:
    """The Edit button in Settings: give an APIs ID a new name. Its login, ID
    number and downloads stay the same; new files and sheets use the new name."""
    if not env_file.is_file():
        raise FileNotFoundError("Provider credential file is missing.")
    name = " ".join(_clean_value(name, "name").split())
    if not name:
        raise ValueError("Enter a name for the ID.")
    if len(name) > 60:
        raise ValueError("Keep the ID name to 60 characters or fewer.")
    with _credentials_lock:
        values = dotenv_values(env_file)
        slots = api_portal_slots(values)
        if account_id not in slots or api_row_state(values, account_id) == "deleted":
            raise ValueError("An account identifier is invalid.")
        old_name = slots[account_id][0]
        if any(existing.lower() == name.lower() for row, (existing, _) in slots.items()
               if row != account_id and api_row_state(values, row) != "deleted"):
            raise ValueError("Another API ID already has that name.")
        if name != old_name:
            default = _API_PORTAL_SLOTS.get(account_id, ("", ""))[0]
            # Back to a built-in ID's original name: drop the override.
            stored = "" if account_id in _API_PORTAL_SLOTS and name == default else name
            _write_updates_atomically(env_file, {f"APIS_{account_id}_NAME": stored})
    return {"account_id": account_id, "name": name, "old_name": old_name}


def _credential_keys(
    key_prefix: str, account_id: str, slots: Mapping[str, tuple[str, str]] | None = None
) -> tuple[str, str]:
    if key_prefix == "MROBOTICS":
        prefix = f"MROBOTICS_{account_id}"
    elif key_prefix == "APIS":
        # A removed API row (e.g. "11", the old second Bansal ID) maps to keys nobody uses.
        prefix = (slots or _API_PORTAL_SLOTS).get(account_id, ("", f"APIS_REMOVED_{account_id}"))[1]
    else:
        prefix = f"ACCOUNT_{account_id}"
    return f"{prefix}_USERNAME", f"{prefix}_PASSWORD"


def _clean_value(value: str, field_name: str) -> str:
    if not isinstance(value, str):
        raise ValueError(f"Account {field_name} must be text.")
    if "\n" in value or "\r" in value or "\0" in value:
        raise ValueError(f"Account {field_name} cannot contain line breaks.")
    return value.strip()


def _write_updates_atomically(env_file: Path, updates: Mapping[str, str]) -> None:
    file_descriptor, temporary_name = tempfile.mkstemp(
        prefix=f"{env_file.name}.", suffix=".tmp", dir=str(env_file.parent)
    )
    os.close(file_descriptor)

    try:
        shutil.copyfile(env_file, temporary_name)
        for key, value in updates.items():
            success, _, _ = set_key(
                temporary_name, key, value, quote_mode="always"
            )
            if not success:
                raise OSError("Could not update the provider credential file.")
        os.replace(temporary_name, env_file)
    finally:
        if os.path.exists(temporary_name):
            os.remove(temporary_name)
