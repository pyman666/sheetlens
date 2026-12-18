"""JSON-backed, versioned config storage with no database dependency."""

from __future__ import annotations

import hashlib
import json
import os
import threading
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Literal, Protocol

from pydantic import BaseModel, ConfigDict, Field

from .spec import LongSpec, WideSpec, parse_spec


class ConfigRecord(BaseModel):
    """Persisted version of a declarative spec."""

    model_config = ConfigDict(extra="forbid")

    schema_version: Literal[1] = 1
    client: str
    version: int = Field(..., ge=1)
    status: Literal["pending", "active", "retired"] = "pending"
    spec: dict[str, Any]
    summary: str = ""
    created_by: str = ""
    created_at: datetime


class ConfigStore(Protocol):
    """Minimal storage protocol used by higher-level services."""

    def save(
        self,
        client: str,
        spec: LongSpec | WideSpec | dict | str,
        *,
        status: Literal["pending", "active"] = "pending",
        summary: str = "",
        created_by: str = "",
    ) -> ConfigRecord: ...

    def activate(self, client: str, version: int) -> ConfigRecord: ...

    def load(self, client: str, version: int | None = None) -> ConfigRecord | None: ...

    def list(self, client: str) -> list[ConfigRecord]: ...


class FileConfigStore:
    """Local JSON-file config store.

    Each saved spec is an immutable numbered version. Activation flips the
    active pointer by rewriting JSON records atomically; no SQLAlchemy or
    external service is required.
    """

    def __init__(self, root: str | Path):
        self.root = Path(root)
        self._lock = threading.RLock()

    @staticmethod
    def _validate_client(client: str) -> str:
        value = client.strip()
        if not value:
            raise ValueError("client must not be empty")
        return value

    def _client_dir(self, client: str) -> Path:
        digest = hashlib.sha256(client.encode("utf-8")).hexdigest()[:24]
        return self.root / digest

    @staticmethod
    def _version_path(client_dir: Path, version: int) -> Path:
        return client_dir / f"v{version:04d}.json"

    @staticmethod
    def _write_record(path: Path, record: ConfigRecord) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
        payload = record.model_dump(mode="json")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, path)

    @staticmethod
    def _read_record(path: Path) -> ConfigRecord:
        return ConfigRecord.model_validate_json(path.read_text(encoding="utf-8"))

    def list(self, client: str) -> list[ConfigRecord]:
        client = self._validate_client(client)
        directory = self._client_dir(client)
        if not directory.exists():
            return []
        paths = sorted(directory.glob("v*.json"))
        records = []
        for path in paths:
            try:
                records.append(self._read_record(path))
            except (OSError, ValueError):
                continue
        return sorted(records, key=lambda record: record.version)

    def _next_version(self, client_dir: Path) -> int:
        versions: list[int] = []
        if client_dir.exists():
            for path in client_dir.glob("v*.json"):
                try:
                    versions.append(int(path.stem[1:]))
                except ValueError:
                    continue
        return max(versions, default=0) + 1

    def save(
        self,
        client: str,
        spec: LongSpec | WideSpec | dict | str,
        *,
        status: Literal["pending", "active"] = "pending",
        summary: str = "",
        created_by: str = "",
    ) -> ConfigRecord:
        client = self._validate_client(client)
        validated = parse_spec(spec)
        with self._lock:
            client_dir = self._client_dir(client)
            client_dir.mkdir(parents=True, exist_ok=True)
            version = self._next_version(client_dir)
            record = ConfigRecord(
                client=client,
                version=version,
                status=status,
                spec=validated.model_dump(mode="json"),
                summary=summary,
                created_by=created_by,
                created_at=datetime.now(timezone.utc),
            )
            self._write_record(self._version_path(client_dir, version), record)
            if status == "active":
                for older in self.list(client):
                    if older.version != version and older.status == "active":
                        retired = older.model_copy(update={"status": "retired"})
                        self._write_record(self._version_path(client_dir, older.version), retired)
            return record

    def activate(self, client: str, version: int) -> ConfigRecord:
        client = self._validate_client(client)
        with self._lock:
            target = self.load(client, version=version)
            if target is None:
                raise KeyError(f"config version {version} for client {client!r} does not exist")
            client_dir = self._client_dir(client)
            for record in self.list(client):
                if record.version == version:
                    updated = record.model_copy(update={"status": "active"})
                elif record.status == "active":
                    updated = record.model_copy(update={"status": "retired"})
                else:
                    continue
                self._write_record(self._version_path(client_dir, record.version), updated)
                if record.version == version:
                    target = updated
            return target

    def load(self, client: str, version: int | None = None) -> ConfigRecord | None:
        client = self._validate_client(client)
        client_dir = self._client_dir(client)
        if version is not None:
            path = self._version_path(client_dir, version)
            if not path.exists():
                return None
            return self._read_record(path)
        active = [record for record in self.list(client) if record.status == "active"]
        if not active:
            return None
        return max(active, key=lambda record: record.version)
