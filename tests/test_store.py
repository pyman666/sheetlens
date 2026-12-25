"""Versioned JSON config store tests."""

from __future__ import annotations

import json

import pytest

from sheetlens import FileConfigStore, parse_spec
from tests.helpers import long_spec, wide_spec


def test_file_config_store_versions_and_activation(tmp_path):
    store = FileConfigStore(tmp_path / "configs")
    client = "demo/client"
    assert store.list(client) == []
    assert store.load(client) is None

    first = store.save(client, long_spec(), summary="first", created_by="tester")
    assert first.version == 1
    assert first.status == "pending"
    assert first.client == client
    assert first.schema_version == 1
    assert first.created_at.tzinfo is not None
    assert parse_spec(first.spec) == long_spec()
    assert store.load(client) is None
    assert store.load(client, version=1) == first

    active = store.activate(client, 1)
    assert active.status == "active"
    assert store.load(client) == active

    second = store.save(client, wide_spec(), summary="second")
    assert second.version == 2
    assert second.status == "pending"
    assert store.load(client).version == 1  # pending version is not active yet
    assert parse_spec(second.spec) == wide_spec()

    activated = store.activate(client, 2)
    assert activated.status == "active"
    assert store.load(client).version == 2
    first_after = store.load(client, version=1)
    assert first_after is not None and first_after.status == "retired"
    assert parse_spec(first_after.spec) == long_spec()

    records = store.list(client)
    assert [record.version for record in records] == [1, 2]
    assert [record.status for record in records] == ["retired", "active"]

    third = store.save(client, long_spec(), status="active", summary="third")
    assert third.version == 3 and third.status == "active"
    assert [(record.version, record.status) for record in store.list(client)] == [
        (1, "retired"),
        (2, "retired"),
        (3, "active"),
    ]


def test_file_config_store_validation_and_errors(tmp_path):
    store = FileConfigStore(tmp_path / "configs")
    with pytest.raises(ValueError, match="client"):
        store.save("  ", long_spec())
    with pytest.raises(ValueError, match="status"):
        store.save("demo", long_spec(), status="retired")  # type: ignore[arg-type]
    assert store.list("demo") == []
    with pytest.raises(ValueError):
        store.save("demo", {"layout": "long", "fields": []})
    with pytest.raises(KeyError):
        store.activate("demo", 999)
    assert store.load("fresh") is None

    store.save("client-a", long_spec())
    store.save("client-b", wide_spec())
    assert len(store.list("client-a")) == 1
    assert len(store.list("client-b")) == 1
    assert parse_spec(store.list("client-b")[0].spec).layout == "wide"


def test_file_config_store_activation_switches_pointer_without_rewriting_records(tmp_path):
    root = tmp_path / "configs"
    store = FileConfigStore(root)
    client = "demo/client"
    store.save(client, long_spec())
    store.save(client, wide_spec())
    client_dir = next(root.iterdir())
    first_path = client_dir / "v0001.json"
    first_bytes = first_path.read_bytes()
    assert not (client_dir / "active.json").exists()

    activated = store.activate(client, 1)
    assert activated.version == 1
    assert activated.status == "active"
    assert first_path.read_bytes() == first_bytes
    assert store.load(client).version == 1
    assert store.load(client, version=2).status == "pending"

    second = store.activate(client, 2)
    assert second.version == 2
    assert second.status == "active"
    assert first_path.read_bytes() == first_bytes
    assert store.load(client).version == 2
    assert store.load(client, version=1).status == "retired"
    assert [record.status for record in store.list(client)] == ["retired", "active"]

    pointer = json.loads((client_dir / "active.json").read_text(encoding="utf-8"))
    assert pointer == {"version": 2, "history": [1, 2]}


def test_file_config_store_rejects_invalid_versions_and_corrupt_records(tmp_path):
    root = tmp_path / "configs"
    store = FileConfigStore(root)
    store.save("demo", long_spec())
    with pytest.raises(ValueError, match="positive integer"):
        store.activate("demo", 0)
    with pytest.raises(ValueError, match="positive integer"):
        store.activate("demo", True)
    with pytest.raises(ValueError, match="positive integer"):
        store.load("demo", version=True)
    with pytest.raises(KeyError):
        store.activate("demo", 2)

    client_dir = next(root.iterdir())
    (client_dir / "v9999.json").write_text("{broken", encoding="utf-8")
    (client_dir / "v50.json").write_text("{ignored-non-canonical", encoding="utf-8")
    assert store.load("demo", version=9999) is None
    assert [record.version for record in store.list("demo")] == [1]

    # Non-canonical v50.json does not affect next version numbering; canonical v9999.json does.
    (client_dir / "v9999.json").unlink()
    nxt = store.save("demo", long_spec())
    assert nxt.version == 2
