"""Local SharePoint host registrations and private browser session files."""
from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import urlsplit

from . import config
from .errors import CliError


@dataclass(frozen=True)
class Tenant:
    name: str
    host: str

    @property
    def session_file(self) -> Path:
        return config.SESSION_DIR / "sharepoint" / f"{self.name}.json"

    @property
    def signin_hint(self) -> str:
        account = f" --account {config.ACTIVE_ACCOUNT}" if config.ACTIVE_ACCOUNT else ""
        return f"outlook-cli{account} tenant signin {self.name}"


def _registry_file() -> Path:
    if config.ACTIVE_ACCOUNT:
        return config.ACCOUNTS_CONFIG_DIR / config.ACTIVE_ACCOUNT / "sharepoint-hosts.json"
    return config.CONFIG_DIR / "sharepoint-hosts.json"


def _validate(name: str, host: str) -> Tenant:
    if not re.fullmatch(r"[a-z0-9][a-z0-9_-]{0,63}", name):
        raise CliError("Use a tenant name with lowercase letters, digits, underscores and hyphens.")
    if not re.fullmatch(r"[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.sharepoint\.com", host):
        raise CliError("Use a SharePoint Online hostname such as example.sharepoint.com, without a URL.")
    return Tenant(name, host)


def write_private_json(path: Path, data) -> None:
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with NamedTemporaryFile(mode="w", dir=path.parent, delete=False) as tmp:
        temporary = Path(tmp.name)
        try:
            json.dump(data, tmp)
            tmp.flush()
            os.fsync(tmp.fileno())
            temporary.replace(path)
        finally:
            temporary.unlink(missing_ok=True)


def tenants() -> dict[str, Tenant]:
    try:
        entries = json.loads(_registry_file().read_text())
        return {name: _validate(name, host) for name, host in entries.items()}
    except FileNotFoundError:
        return {}
    except (OSError, ValueError, AttributeError, TypeError):
        raise CliError("Cannot read the SharePoint host registry.") from None


def add_tenant(name: str, host: str) -> Tenant:
    target = _validate(name, host.lower())
    existing = tenants()
    if name in existing or any(t.host == target.host for t in existing.values()):
        raise CliError("That tenant name or hostname is already registered. Remove the entry first.")
    target.session_file.unlink(missing_ok=True)
    write_private_json(_registry_file(), {**{k: v.host for k, v in existing.items()}, name: target.host})
    return target


def remove_tenant(name: str) -> None:
    existing = tenants()
    target = existing.pop(name, None)
    if target is None:
        raise CliError("Unknown SharePoint tenant. Run 'outlook-cli tenant list'.")
    target.session_file.unlink(missing_ok=True)
    write_private_json(_registry_file(), {k: v.host for k, v in existing.items()})


def pick_tenant(ref: str | None = None, name: str | None = None) -> Tenant | None:
    entries = tenants()
    if name is None and not entries:
        return None
    try:
        url = urlsplit(ref or "")
        host = url.hostname
    except ValueError:
        if name is None:
            return None
        raise CliError("Invalid SharePoint URL.") from None
    if name is None:
        return next((t for t in entries.values() if t.host == host), None)
    target = entries.get(name)
    if target is None:
        raise CliError("Unknown SharePoint tenant. Run 'outlook-cli tenant list'.")
    if (url.netloc or url.scheme) and host != target.host:
        raise CliError("The URL host does not match the selected SharePoint tenant.")
    return target
