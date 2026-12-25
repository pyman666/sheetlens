"""JSON-backed, versioned config storage with no database dependency."""

from __future__ import annotations

import hashlib
import json
import os
import threading
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, Literal, Protocol

from pydantic import BaseModel, ConfigDict, Field

from ._validation import validate_positive_int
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


@dataclass(frozen=True)
class _ActivePointer:
    version: int
    history: frozenset[int]


class FileConfigStore:
    """Local JSON-file config store for single-process use.

    Each saved spec is an immutable numbered record. Activation atomically
    switches an ``active.json`` pointer via ``os.replace``; record files are
    never rewritten, so a crash cannot lose the previous active version.

    Concurrency and recovery boundaries:
    - Locking is thread-local (``threading.RLock``); concurrent writers across
      multiple OS processes should use a database-backed ``ConfigStore``.
    - If ``active.json`` is missing or corrupted, ``load()`` falls back to the
      highest numbered record whose stored status is ``"active"``.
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

    @staticmethod
    def _validate_version(version: int) -> int:
        return validate_positive_int(version, "version")

    def _client_dir(self, client: str) -> Path:
        digest = hashlib.sha256(client.encode("utf-8")).hexdigest()[:24]
        return self.root / digest

    @staticmethod
    def _version_path(client_dir: Path, version: int) -> Path:
        return client_dir / f"v{version:04d}.json"

    @staticmethod
    def _active_path(client_dir: Path) -> Path:
        return client_dir / "active.json"

    @staticmethod
    def _write_json_atomic(path: Path, payload: object) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
        tmp.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(tmp, path)

    def _write_record(self, path: Path, record: ConfigRecord) -> None:
        self._write_json_atomic(path, record.model_dump(mode="json"))

    @staticmethod
    def _read_record(path: Path) -> ConfigRecord:
        return ConfigRecord.model_validate_json(path.read_text(encoding="utf-8"))

    def _read_active_pointer(self, client_dir: Path) -> _ActivePointer | None:
        path = self._active_path(client_dir)
        if not path.exists():
            return None
        try:
            payload = json.loads(path.read_text(encoding="utf-8"))
            version = payload["version"]
            raw_history = payload.get("history", [version])
        except (OSError, ValueError, KeyError, TypeError, AttributeError):
            return None
        if (
            isinstance(version, bool)
            or not isinstance(version, int)
            or version < 1
            or not isinstance(raw_history, list)
        ):
            return None
        history: set[int] = {version}
        for item in raw_history:
            if isinstance(item, bool) or not isinstance(item, int) or item < 1:
                return None
            history.add(item)
        return _ActivePointer(version=version, history=frozenset(history))

    def _write_active_pointer(self, client_dir: Path, version: int) -> _ActivePointer:
        existing = self._read_active_pointer(client_dir)
        history = set(existing.history) if existing is not None else set()
        history.add(version)
        pointer = _ActivePointer(version=version, history=frozenset(history))
        self._write_json_atomic(
            self._active_path(client_dir),
            {"version": pointer.version, "history": sorted(pointer.history)},
        )
        return pointer

    @staticmethod
    def _apply_active_status(record: ConfigRecord, pointer: _ActivePointer | None) -> ConfigRecord:
        if pointer is None:
            return record
        if record.version == pointer.version:
            status = "active"
        elif record.version in pointer.history or record.status == "active":
            status = "retired"
        else:
            status = record.status
        if status == record.status:
            return record
        return record.model_copy(update={"status": status})

    def _read_all_raw(self, client: str) -> tuple[Path, list[ConfigRecord]]:
        client = self._validate_client(client)
        directory = self._client_dir(client)
        records: list[ConfigRecord] = []
        if not directory.exists():
            return directory, records
        for path in sorted(directory.glob("v*.json")):
            try:
                version = int(path.stem[1:])
            except ValueError:
                continue
            if path != self._version_path(directory, version):
                continue
            try:
                records.append(self._read_record(path))
            except (OSError, ValueError):
                continue
        records.sort(key=lambda record: record.version)
        return directory, records

    def list(self, client: str) -> list[ConfigRecord]:
        directory, records = self._read_all_raw(client)
        pointer = self._read_active_pointer(directory)
        return [self._apply_active_status(record, pointer) for record in records]

    def _next_version(self, client_dir: Path) -> int:
        versions: list[int] = []
        if client_dir.exists():
            for path in client_dir.glob("v*.json"):
                try:
                    version = int(path.stem[1:])
                except ValueError:
                    continue
                if path == self._version_path(client_dir, version):
                    versions.append(version)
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
        if status not in ("pending", "active"):
            raise ValueError(f"status must be 'pending' or 'active', got {status!r}")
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
                created_at=datetime.now(UTC),
            )
            self._write_record(self._version_path(client_dir, version), record)
            if status == "active":
                self._write_active_pointer(client_dir, version)
            return record

    def activate(self, client: str, version: int) -> ConfigRecord:
        client = self._validate_client(client)
        version = self._validate_version(version)
        with self._lock:
            client_dir = self._client_dir(client)
            path = self._version_path(client_dir, version)
            if not path.exists():
                raise KeyError(f"config version {version} for client {client!r} does not exist")
            record = self._read_record(path)
            pointer = self._write_active_pointer(client_dir, version)
            return self._apply_active_status(record, pointer)

    def load(self, client: str, version: int | None = None) -> ConfigRecord | None:
        client = self._validate_client(client)
        client_dir = self._client_dir(client)
        pointer = self._read_active_pointer(client_dir)
        if version is not None:
            version = self._validate_version(version)
            path = self._version_path(client_dir, version)
            if not path.exists():
                return None
            try:
                record = self._read_record(path)
            except (OSError, ValueError):
                return None
            return self._apply_active_status(record, pointer)

        if pointer is not None:
            path = self._version_path(client_dir, pointer.version)
            if path.exists():
                loaded: ConfigRecord | None
                try:
                    loaded = self._read_record(path)
                except (OSError, ValueError):
                    loaded = None
                if loaded is not None:
                    return self._apply_active_status(loaded, pointer)

        # No usable pointer: fall back to the highest stored active record.
        _, records = self._read_all_raw(client)
        active: list[ConfigRecord] = []
        for record in records:
            resolved = self._apply_active_status(record, pointer)
            if resolved.status == "active":
                active.append(resolved)
        if not active:
            return None
        return max(active, key=lambda record: record.version)
