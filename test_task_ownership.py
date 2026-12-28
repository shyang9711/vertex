from __future__ import annotations

import unittest
import copy

try:
    from vertex.utils.helpers import (
        generate_client_uid,
        get_permanent_client_uid,
        resolve_client_idx_by_permanent_uid,
        task_belongs_to_client_uid,
        resolve_task_owner_idx,
        resolve_task_owner,
        effective_task_association,
        make_task_client_association,
        make_standalone_task_association,
        task_owner_display_name,
    )

except ModuleNotFoundError:

    from utils.helpers import (
        generate_client_uid,
        get_permanent_client_uid,
        resolve_client_idx_by_permanent_uid,
        task_belongs_to_client_uid,
        resolve_task_owner_idx,
        resolve_task_owner,
        effective_task_association,
        make_task_client_association,
        make_standalone_task_association,
        task_owner_display_name,
    )


class TaskOwnershipTests(unittest.TestCase):

    def setUp(self):

        self.client_a = {
            "uid": generate_client_uid(),
            "name": "TEST CLIENT A",
            "ein": "00-0000001",
        }

        self.client_b = {
            "uid": generate_client_uid(),
            "name": "TEST CLIENT B",
            "ein": "00-0000002",
        }

        self.clients = [
            self.client_a,
            self.client_b,
        ]

        self.task = {
            "id": generate_client_uid(),
            "title": "TEST TASK",
            "client_idx": 0,
            "client_name": "TEST CLIENT A",
            "client_id": "ein:000000001",
            "completed": ["2026-12-01"],
            "cancelled": [],
        }

        self.task.update(
            make_task_client_association(
                self.client_a
            )
        )

    def test_correct_client_ownership(self):

        self.assertTrue(
            task_belongs_to_client_uid(
                self.task,
                self.client_a,
            )
        )

        self.assertFalse(
            task_belongs_to_client_uid(
                self.task,
                self.client_b,
            )
        )

    def test_client_rename(self):

        self.client_a["name"] = (
            "RENAMED CLIENT"
        )

        self.assertTrue(
            task_belongs_to_client_uid(
                self.task,
                self.client_a,
            )
        )

        self.assertEqual(
            task_owner_display_name(
                self.task,
                self.clients,
            ),
            "RENAMED CLIENT",
        )

    def test_ein_change(self):

        self.client_a["ein"] = (
            "00-0000003"
        )

        self.assertTrue(
            task_belongs_to_client_uid(
                self.task,
                self.client_a,
            )
        )

    def test_client_without_ein(self):

        self.client_a["ein"] = ""

        self.assertTrue(
            task_belongs_to_client_uid(
                self.task,
                self.client_a,
            )
        )

    def test_client_list_reordering(self):

        reordered = [
            self.client_b,
            self.client_a,
        ]

        self.assertEqual(
            resolve_task_owner_idx(
                self.task,
                reordered,
            ),
            1,
        )

    def test_stale_client_index(self):

        self.task["client_idx"] = 1

        self.assertEqual(
            resolve_task_owner_idx(
                self.task,
                self.clients,
            ),
            0,
        )

    def test_deleted_client(self):

        remaining = [
            self.client_b
        ]

        self.assertIsNone(
            resolve_task_owner(
                self.task,
                remaining,
            )
        )

        self.assertEqual(
            effective_task_association(
                self.task,
                remaining,
            ),
            "orphaned",
        )

    def test_recreated_client(self):

        recreated = copy.deepcopy(
            self.client_a
        )

        recreated["uid"] = (
            generate_client_uid()
        )

        self.assertFalse(
            task_belongs_to_client_uid(
                self.task,
                recreated,
            )
        )

        self.assertIsNone(
            resolve_task_owner(
                self.task,
                [recreated, self.client_b],
            )
        )

    def test_duplicate_client_names(self):

        self.client_b["name"] = (
            self.client_a["name"]
        )

        self.assertEqual(
            resolve_task_owner_idx(
                self.task,
                self.clients,
            ),
            0,
        )

    def test_standalone_task(self):

        task = {
            "client_name": self.client_a["name"],
            "client_idx": 0,
            "client_id": "ein:000000001",
        }

        task.update(
            make_standalone_task_association()
        )

        self.assertIsNone(
            resolve_task_owner(
                task,
                self.clients,
            )
        )

        self.assertFalse(
            task_belongs_to_client_uid(
                task,
                self.client_a,
            )
        )

        self.assertEqual(
            effective_task_association(
                task,
                self.clients,
            ),
            "standalone",
        )

    def test_explicit_orphan_remains_orphaned(self):

        self.task["association_type"] = (
            "orphaned"
        )

        self.assertIsNone(
            resolve_task_owner(
                self.task,
                self.clients,
            )
        )

        self.assertEqual(
            effective_task_association(
                self.task,
                self.clients,
            ),
            "orphaned",
        )

    def test_duplicate_uuid_resolution(self):

        duplicate = copy.deepcopy(
            self.client_a
        )

        self.assertIsNone(
            resolve_task_owner_idx(
                self.task,
                [
                    self.client_a,
                    duplicate,
                ],
            )
        )

    def test_invalid_uuid(self):

        self.task["client_uid"] = (
            "invalid-uuid"
        )

        self.assertIsNone(
            resolve_task_owner(
                self.task,
                self.clients,
            )
        )

        self.assertEqual(
            effective_task_association(
                self.task,
                self.clients,
            ),
            "invalid",
        )

    def test_legacy_task_does_not_auto_attach(self):

        task = {
            "client_idx": 0,
            "client_name": self.client_a["name"],
            "client_id": "ein:000000001",
        }

        self.assertIsNone(
            resolve_task_owner(
                task,
                self.clients,
            )
        )

        self.assertEqual(
            effective_task_association(
                task,
                self.clients,
            ),
            "legacy",
        )

    def test_resolution_does_not_modify_task(self):

        before = copy.deepcopy(
            self.task
        )

        resolve_task_owner(
            self.task,
            self.clients,
        )

        effective_task_association(
            self.task,
            self.clients,
        )

        task_owner_display_name(
            self.task,
            self.clients,
        )

        self.assertEqual(
            before,
            self.task,
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)