import os
import shutil
import tempfile
import threading
from pathlib import Path
from typing import Mapping, Sequence, TypedDict

from dotenv import dotenv_values, set_key


_PROVIDERS = {
    "mrobo": ("MROBO", 30, "MROBOTICS"),
    "realrobo": ("RealROBO", 30, "ACCOUNT"),
}
_credentials_lock = threading.RLock()


class ProviderAccountStatus(TypedDict):
    account_id: str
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

    providers = []
    for provider_id, (label, account_count, key_prefix) in _PROVIDERS.items():
        accounts = []
        for number in range(1, account_count + 1):
            account_id = f"{number:02d}"
            username_key, password_key = _credential_keys(key_prefix, account_id)
            accounts.append(
                {
                    "account_id": account_id,
                    "username": (values.get(username_key) or "").strip(),
                    "password_configured": bool(
                        (values.get(password_key) or "").strip()
                    ),
                }
            )
        providers.append(
            {"id": provider_id, "label": label, "accounts": accounts}
        )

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

            username_key, password_key = _credential_keys(key_prefix, account_id)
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
                key_prefix, account_id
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
    if account_id not in valid_account_ids:
        raise ValueError("An account identifier is invalid.")

    with _credentials_lock:
        values = dotenv_values(env_file)
        remaining_accounts = 0
        for number in range(1, account_count + 1):
            other_id = f"{number:02d}"
            if other_id == account_id:
                continue
            username_key, password_key = _credential_keys(key_prefix, other_id)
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

        username_key, password_key = _credential_keys(key_prefix, account_id)
        _write_updates_atomically(
            env_file, {username_key: "", password_key: ""}
        )


def _credential_keys(key_prefix: str, account_id: str) -> tuple[str, str]:
    if key_prefix == "MROBOTICS":
        prefix = f"MROBOTICS_{account_id}"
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
