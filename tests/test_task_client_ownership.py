# tests/test_task_client_ownership.py
from __future__ import annotations

import pathlib
import sys

if __package__ in (None, ""):
    _ROOT = pathlib.Path(__file__).resolve().parents[1]
    if str(_ROOT) not in sys.path:
        sys.path.insert(0, str(_ROOT))


def _helpers():
    try:
        from utils.helpers import (
            canonical_client_id,
            task_belongs_to_client,
            heal_task_client_id,
            client_id_for_save,
            resolve_client_idx_for_task,
        )
    except ModuleNotFoundError:
        from vertex.utils.helpers import (
            canonical_client_id,
            task_belongs_to_client,
            heal_task_client_id,
            client_id_for_save,
            resolve_client_idx_for_task,
        )
    return (
        canonical_client_id,
        task_belongs_to_client,
        heal_task_client_id,
        client_id_for_save,
        resolve_client_idx_for_task,
    )


def test_wrong_idx_correct_id_does_not_match_wrong_client():
    canonical_client_id, task_belongs_to_client, _, _, _ = _helpers()
    sk = {"name": "SK Artisan Foods LLC", "ein": "39-5072275", "id": "ein:395072275", "is_individual": False}
    genesis = {"name": "GENESIS AUTO", "ein": "26-4012846", "id": "ein:264012846", "is_individual": False}
    assert canonical_client_id(sk) == "ein:395072275"
    task = {
        "title": "PAYROLL GENESIS",
        "client_name": "GENESIS AUTO",
        "client_id": "ein:264012846",
        "client_idx": 391,  # SK's index — stale
    }
    assert task_belongs_to_client(task, genesis) is True
    assert task_belongs_to_client(task, sk) is False


def test_heal_fills_client_id_from_name_not_idx():
    _, task_belongs_to_client, heal_task_client_id, _, _ = _helpers()
    clients = [
        {"name": "Fairway Pizza Inc", "ein": "41-4196063", "id": "ein:414196063", "is_individual": False},
        {"name": "New Insight Wealth Advisors", "ein": "87-4215565", "id": "ein:874215565", "is_individual": False},
    ]
    task = {
        "title": "PAYROLL FAIRWAY",
        "client_name": "Fairway Pizza Inc",
        "client_idx": 1,  # points at New Insight — stale
        # no client_id
    }
    assert heal_task_client_id(task, clients) is True
    assert task["client_id"] == "ein:414196063"
    assert task_belongs_to_client(task, clients[0]) is True
    assert task_belongs_to_client(task, clients[1]) is False


def test_heal_prefers_name_when_digit_hit_disagrees():
    _, task_belongs_to_client, heal_task_client_id, _, _ = _helpers()
    fairway = {"name": "Fairway Pizza Inc", "ein": "41-4196063", "id": "ein:414196063", "is_individual": False}
    insight = {"name": "New Insight Wealth Advisors", "ein": "87-4215565", "id": "ein:874215565", "is_individual": False}
    clients = [fairway, insight]
    task = {
        "title": "PAYROLL",
        "client_name": "Fairway Pizza Inc",
        "client_id": "874215565",  # bare digits of New Insight
    }
    assert task_belongs_to_client(task, insight) is True
    assert task_belongs_to_client(task, fairway) is False
    assert heal_task_client_id(task, clients) is True
    assert task["client_id"] == "ein:414196063"
    assert task_belongs_to_client(task, fairway) is True
    assert task_belongs_to_client(task, insight) is False

    # Agreeing bare digits are still canonicalized to the name's id.
    agreeing = {"client_name": "Fairway Pizza Inc", "client_id": "414196063"}
    assert heal_task_client_id(agreeing, clients) is True
    assert agreeing["client_id"] == "ein:414196063"

    # A prefixed id that already resolves is not replaced by a different name.
    prefixed = {"client_name": "Fairway Pizza Inc", "client_id": "ein:874215565"}
    assert heal_task_client_id(prefixed, clients) is False
    assert prefixed["client_id"] == "ein:874215565"


def test_ein_prefix_does_not_match_ssn_with_same_digits():
    _, task_belongs_to_client, heal_task_client_id, _, _ = _helpers()
    business = {"name": "Acme LLC", "ein": "12-3456789", "id": "ein:123456789", "is_individual": False}
    person = {"name": "Jane Doe", "ssn": "123-45-6789", "id": "ssn:123456789", "is_individual": True}
    ein_task = {"client_id": "ein:123456789", "client_name": "Acme LLC"}
    ssn_task = {"client_id": "ssn:123-45-6789", "client_name": "Jane Doe"}
    assert task_belongs_to_client(ein_task, business) is True
    assert task_belongs_to_client(ein_task, person) is False
    assert task_belongs_to_client(ssn_task, person) is True
    assert task_belongs_to_client(ssn_task, business) is False
    # Longer than 9 digits must not fall back to the last 9.
    assert task_belongs_to_client({"client_id": "1234567890"}, business) is False
    assert task_belongs_to_client({"client_id": "ein:1234567890"}, business) is False

    # Bare 9 digits still match both; heal then follows the unique name.
    bare = {"client_id": "123456789", "client_name": "Jane Doe"}
    assert task_belongs_to_client(bare, business) is True
    assert task_belongs_to_client(bare, person) is True
    assert heal_task_client_id(bare, [business, person]) is True
    assert bare["client_id"] == "ssn:123456789"


def test_cleared_client_name_clears_client_id():
    _, _, _, client_id_for_save, _ = _helpers()
    kept = "ein:414196063"
    assert client_id_for_save(None, "", "Fairway Pizza Inc", kept) == ""
    assert client_id_for_save("", "", "Fairway Pizza Inc", kept) == ""
    assert client_id_for_save("   ", "", "Fairway Pizza Inc", kept) == ""
    # Resolved live id wins over the previous owner.
    assert client_id_for_save("Other Co", "ein:111111111", "Fairway Pizza Inc", kept) == "ein:111111111"
    # Same client still shown, live resolution failed → keep the opened id.
    assert client_id_for_save("Fairway Pizza Inc", "", "Fairway Pizza Inc", kept) == kept
    assert client_id_for_save("fairway pizza inc", "", "Fairway Pizza Inc", kept) == kept
    # A different name that did not resolve must not keep the old id.
    assert client_id_for_save("Someone Else", "", "Fairway Pizza Inc", kept) == ""


def test_resolve_ignores_stale_client_idx():
    _, _, _, _, resolve_client_idx_for_task = _helpers()
    clients = [
        {"name": "SK Artisan Foods LLC", "ein": "39-5072275", "id": "ein:395072275", "is_individual": False},
        {"name": "GENESIS AUTO", "ein": "26-4012846", "id": "ein:264012846", "is_individual": False},
        {"name": "Brand New LLC", "ein": "11-2223333", "id": "ein:112223333", "is_individual": False},
    ]
    # Stale idx points at SK; stable id says Genesis
    task = {
        "client_id": "ein:264012846",
        "client_name": "GENESIS AUTO",
        "client_idx": 0,
    }
    assert resolve_client_idx_for_task(task, clients) == 1
    # New client: only name, no id yet — unique name wins over wrong idx
    new_task = {"client_name": "Brand New LLC", "client_idx": 0}
    assert resolve_client_idx_for_task(new_task, clients) == 2
    # Wrong idx alone with no id/name match → None (do not trust idx)
    assert resolve_client_idx_for_task({"client_idx": 0}, clients) is None


if __name__ == "__main__":
    test_wrong_idx_correct_id_does_not_match_wrong_client()
    test_heal_fills_client_id_from_name_not_idx()
    test_heal_prefers_name_when_digit_hit_disagrees()
    test_ein_prefix_does_not_match_ssn_with_same_digits()
    test_cleared_client_name_clears_client_id()
    test_resolve_ignores_stale_client_idx()
    print("OK")
