"""Synthetic-only tests. No Windows, Office, network or tenant operations."""
from __future__ import annotations

import copy
import json
import unittest
from unittest.mock import patch

from ecosystem_snapshot import analyze_snapshot


def snapshot(**sections):
    return {"schema_version": 1, **sections}


def codes(result):
    return {f["code"] for f in result["findings"]}


def by_code(result, code):
    return next(f for f in result["findings"] if f["code"] == code)


class EcosystemSnapshotTests(unittest.TestCase):
    def test_complete_scoped_fixture_is_observed_not_verified(self):
        data = snapshot(
            office={"installer_type": "click_to_run", "inventory": {
                "OfficePackageVersion": "16.0.19725.20170",
                "OfficeProductReleaseIds": ["O365ProPlusRetail", "VisioProRetail"],
            }, "reported_version": "16.0.19725.20170"},
            outlook={"variant": "new", "issue": "search"},
            onedrive={"sync_state": "pending"},
            teams={"variant": "new", "issue": "missing_chat"},
            windows={"spooler_state": "running"},
        )
        result = analyze_snapshot(data)
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["section_count"], 5)
        self.assertEqual(result["metadata"]["verification"], "NOT_VERIFIED")
        self.assertIn("ECO-C2R-INVENTORY", codes(result))
        self.assertIn("ECO-OUTLOOK-NEW-SEARCH", codes(result))
        self.assertIn("ECO-ONEDRIVE-SYNC-PENDING", codes(result))
        self.assertIn("ECO-TEAMS-PRESERVE-LOGS", codes(result))
        for f in result["findings"]:
            self.assertEqual(f["evidence"]["scope"], "synthetic_metadata")
            self.assertEqual(f["evidence"]["verification"], "NOT_VERIFIED")
        exported = json.dumps(result, ensure_ascii=False)
        self.assertNotIn("O365ProPlusRetail", exported)
        self.assertNotIn("VisioProRetail", exported)
        self.assertNotIn("16.0.19725.20170", exported)

    def test_c2r_telemetry_mismatch_does_not_replace_inventory(self):
        result = analyze_snapshot(snapshot(office={"installer_type": "click_to_run", "inventory": {
            "OfficePackageVersion": "16.0.10000.10000",
            "OfficeProductReleaseIds": "O365ProPlusRetail,VisioProRetail",
        }, "reported_version": "16.0.20000.20000"}))
        self.assertIn("ECO-C2R-INVENTORY", codes(result))
        f = by_code(result, "ECO-C2R-TELEMETRY-DRIFT")
        self.assertIn("OfficePackageVersion", f["recommendation"])
        self.assertIn("VersionToReport", f["recommendation"])
        self.assertEqual(by_code(result, "ECO-C2R-INVENTORY")["evidence"]["product_count"], 2)

    def test_c2r_absent_inventory_partial_even_if_telemetry_claims_version(self):
        result = analyze_snapshot(snapshot(office={"installer_type": "click_to_run",
                                                      "reported_version": "16.0.20000.20000"}))
        self.assertEqual(result["status"], "partial")
        self.assertIn("ECO-C2R-INVENTORY-INCOMPLETE", codes(result))
        self.assertNotIn("ECO-C2R-INVENTORY", codes(result))
        self.assertNotIn("ECO-C2R-TELEMETRY-DRIFT", codes(result))

    def test_c2r_empty_product_list_is_incomplete(self):
        result = analyze_snapshot(snapshot(office={"installer_type": "click_to_run", "inventory": {
            "OfficePackageVersion": "16.0.10000.10000", "OfficeProductReleaseIds": []
        }}))
        self.assertEqual(result["status"], "partial")
        self.assertIn("ECO-C2R-INVENTORY-INCOMPLETE", codes(result))

    def test_unknown_installer_not_guessed_from_inventory(self):
        result = analyze_snapshot(snapshot(office={"inventory": {
            "OfficePackageVersion": "16.0.10000.10000",
            "OfficeProductReleaseIds": ["O365ProPlusRetail"]
        }}))
        self.assertEqual(result["status"], "partial")
        self.assertIn("ECO-OFFICE-INSTALLER-UNKNOWN", codes(result))
        self.assertNotIn("ECO-C2R-INVENTORY", codes(result))

    def test_explicit_msi_and_store_distinct_from_c2r(self):
        for installer in ("msi", "store"):
            with self.subTest(installer=installer):
                result = analyze_snapshot(snapshot(office={"installer_type": installer}))
                self.assertEqual(result["status"], "observed")
                self.assertIn("ECO-OFFICE-INSTALLER-DECLARED", codes(result))
                self.assertNotIn("ECO-C2R-INVENTORY-INCOMPLETE", codes(result))

    def test_conflicting_inventory_not_claimed_c2r(self):
        result = analyze_snapshot(snapshot(office={"installer_type": "msi", "inventory": {
            "OfficePackageVersion": "16.0.10000.10000", "OfficeProductReleaseIds": ["O365ProPlusRetail"]
        }}))
        self.assertEqual(result["status"], "partial")
        self.assertIn("ECO-INSTALLER-CONFLICT", codes(result))
        self.assertNotIn("ECO-C2R-INVENTORY", codes(result))

    def test_managed_update_and_activation_are_advisory(self):
        result = analyze_snapshot(snapshot(office={"installer_type": "store", "managed": True,
                                                      "update_state": "failed", "activation_state": "unlicensed"}))
        self.assertIn("ECO-OFFICE-MANAGED-POLICY", codes(result))
        self.assertIn("ECO-OFFICE-UPDATE-FAILED", codes(result))
        f = by_code(result, "ECO-OFFICE-ACTIVATION-REPORTED")
        self.assertIn("quyền sử dụng hợp lệ", f["recommendation"])
        self.assertIn("Không xóa token", f["recommendation"])

    def test_outlook_new_and_classic_startup_search_split(self):
        for issue, suffix in (("startup", "STARTUP"), ("search", "SEARCH")):
            for variant in ("new", "classic"):
                with self.subTest(issue=issue, variant=variant):
                    result = analyze_snapshot(snapshot(outlook={"variant": variant, "issue": issue}))
                    self.assertEqual(result["status"], "observed")
                    self.assertIn("ECO-OUTLOOK-" + variant.upper() + "-" + suffix, codes(result))
                    alternate = "CLASSIC" if variant == "new" else "NEW"
                    self.assertNotIn("ECO-OUTLOOK-" + alternate + "-" + suffix, codes(result))

    def test_outlook_both_or_unknown_prevents_specific_advice(self):
        for variant in ("both", "unknown"):
            result = analyze_snapshot(snapshot(outlook={"variant": variant, "issue": "data_file",
                                                         "data_file_type": "ost", "cloud_sync_verified": True}))
            self.assertEqual(result["status"], "partial")
            self.assertEqual(codes(result), {"ECO-OUTLOOK-VARIANT-UNKNOWN"})

    def test_outlook_new_data_does_not_assume_classic_ost_or_pst(self):
        result = analyze_snapshot(snapshot(outlook={"variant": "new", "issue": "data_file",
                                                    "data_file_type": "pst"}))
        self.assertEqual(codes(result), {"ECO-OUTLOOK-NEW-DATA-FILE"})

    def test_pst_without_backup_and_unknown_file_type_block_action(self):
        for extra, expected in (
            ({"data_file_type": "pst"}, "ECO-OUTLOOK-PST-BACKUP-REQUIRED"),
            ({"data_file_type": "unknown"}, "ECO-OUTLOOK-DATA-TYPE-UNKNOWN"),
            ({}, "ECO-OUTLOOK-DATA-TYPE-UNKNOWN"),
        ):
            result = analyze_snapshot(snapshot(outlook={"variant": "classic", "issue": "data_file", **extra}))
            self.assertIn(expected, codes(result))
            self.assertEqual(result["status"], "partial")
            self.assertEqual(by_code(result, expected)["severity"], "high")

    def test_pst_backup_reported_still_no_native_repair(self):
        result = analyze_snapshot(snapshot(outlook={"variant": "classic", "issue": "data_file",
                                                    "data_file_type": "pst", "backup_verified": True}))
        f = by_code(result, "ECO-OUTLOOK-PST-REVIEW")
        self.assertIn("Giữ nguyên bản gốc", f["recommendation"])
        self.assertIn("không chạy công cụ", f["recommendation"])
        self.assertEqual(f["evidence"]["verification"], "NOT_VERIFIED")

    def test_ost_pending_sync_different_from_reported_sync_neither_delete(self):
        for extra, expected in (({}, "ECO-OUTLOOK-OST-SYNC-UNCONFIRMED"),
                                ({"cloud_sync_verified": True}, "ECO-OUTLOOK-OST-REVIEW"),
                                ({"cloud_sync_verified": False}, "ECO-OUTLOOK-OST-SYNC-UNCONFIRMED")):
            result = analyze_snapshot(snapshot(outlook={"variant": "classic", "issue": "data_file",
                                                        "data_file_type": "ost", **extra}))
            self.assertIn("Không xóa", by_code(result, expected)["recommendation"])

    def test_onedrive_pending_conflicts_do_not_reset_or_unlink(self):
        for state, code in (("pending", "ECO-ONEDRIVE-SYNC-PENDING"),
                            ("conflict", "ECO-ONEDRIVE-CONFLICT"),
                            ("error", "ECO-ONEDRIVE-SYNC-ERROR")):
            result = analyze_snapshot(snapshot(onedrive={"sync_state": state, "unsynced_changes": True}))
            self.assertIn("ECO-ONEDRIVE-UNSYNCED-HOLD", codes(result))
            self.assertIn("Không Reset, Unlink", by_code(result, code)["recommendation"])

    def test_onedrive_synced_contradicts_unsynced_and_cloud_quota_unknown(self):
        result = analyze_snapshot(snapshot(onedrive={"sync_state": "synced", "unsynced_changes": True,
                                                      "cloud_quota_known": False, "placeholder": True,
                                                      "path_issue": "suspected"}))
        self.assertEqual(result["status"], "partial")
        self.assertIn("ECO-ONEDRIVE-STATE-CONFLICT", codes(result))
        self.assertIn("ECO-ONEDRIVE-CLOUD-QUOTA-UNKNOWN", codes(result))
        self.assertIn("ECO-ONEDRIVE-PLACEHOLDER-HOLD", codes(result))
        self.assertIn("ECO-ONEDRIVE-PATH-REVIEW", codes(result))

    def test_onedrive_synced_is_only_reported_not_verified(self):
        result = analyze_snapshot(snapshot(onedrive={"sync_state": "synced"}))
        self.assertIn("ECO-ONEDRIVE-SYNC-REPORTED", codes(result))
        self.assertEqual(by_code(result, "ECO-ONEDRIVE-SYNC-REPORTED")["evidence"]["verification"], "NOT_VERIFIED")

    def test_teams_chat_channel_and_notifications_preserve_cache_logs(self):
        for issue in ("missing_chat", "missing_channel", "unread_notifications"):
            for variant in ("new", "classic", "unknown"):
                with self.subTest(issue=issue, variant=variant):
                    result = analyze_snapshot(snapshot(teams={"variant": variant, "issue": issue}))
                    f = by_code(result, "ECO-TEAMS-PRESERVE-LOGS")
                    self.assertIn("Không xóa cache", f["recommendation"])
                    self.assertEqual(f["evidence"]["source_url"],
                                     "https://learn.microsoft.com/en-us/troubleshoot/microsoftteams/teams-administration/clear-teams-cache")
                    self.assertNotIn("ECO-TEAMS-LOCAL-STARTUP", codes(result))

    def test_teams_ambiguous_startup_does_not_recommend_reset(self):
        result = analyze_snapshot(snapshot(teams={"variant": "both", "issue": "local_startup"}))
        self.assertEqual(result["status"], "partial")
        self.assertEqual(codes(result), {"ECO-TEAMS-VARIANT-UNKNOWN"})

    def test_windows_update_store_printer_disk_network_review_without_actions(self):
        result = analyze_snapshot(snapshot(windows={"update_state": "failed",
            "spooler_state": "stopped", "printer_queue_state": "pending",
            "disk_state": "unstable", "store_state": "launch_error", "network_state": "error"}))
        self.assertEqual(by_code(result, "ECO-WINDOWS-DISK-HOLD")["severity"], "high")
        self.assertIn("Không restart dịch vụ", by_code(result, "ECO-WINDOWS-PRINT-REVIEW")["recommendation"])
        self.assertIn("Không tắt firewall", by_code(result, "ECO-WINDOWS-NETWORK-REVIEW")["recommendation"])
        self.assertIn("ECO-WINDOWS-STORE-REVIEW", codes(result))
        self.assertIn("ECO-WINDOWS-UPDATE-REVIEW", codes(result))

    def test_no_rule_match_is_not_health_certificate(self):
        result = analyze_snapshot(snapshot(windows={"update_state": "current", "disk_state": "ok",
                                                    "spooler_state": "running", "printer_queue_state": "empty"}))
        self.assertEqual(codes(result), {"ECO-NO-RULE-MATCH"})
        self.assertEqual(result["metadata"]["verification"], "NOT_VERIFIED")

    def test_empty_unknown_and_unsupported_schema(self):
        self.assertEqual(analyze_snapshot(snapshot())["status"], "partial")
        self.assertEqual(analyze_snapshot(snapshot(windows={} ))["status"], "partial")
        self.assertEqual(analyze_snapshot(snapshot(outlook={}))["status"], "partial")
        self.assertEqual(analyze_snapshot({"schema_version": 99})["status"], "unsupported")
        self.assertEqual(codes(analyze_snapshot({"schema_version": 99})), {"ECO-SCHEMA-UNSUPPORTED"})

    def test_unexpected_fields_pii_and_malformed_types_fail_closed_not_echoed(self):
        marker = "private-person@example.invalid"
        invalid = [
            {"schema_version": 1, "email": marker},
            {"schema_version": 1, marker: {"unknown": "secret"}},
            snapshot(office={"installer_type": marker}),
            snapshot(office={"inventory": {"OfficePackageVersion": marker}}),
            snapshot(office={"inventory": {"OfficeProductReleaseIds": [marker]}}),
            snapshot(office={"inventory": {"OfficeProductReleaseIds": "AAAAA-BBBBB-CCCCC-DDDDD-EEEEE"}}),
            snapshot(office={"inventory": {"password": marker}}),
            snapshot(outlook={"variant": "new", "issue": "search", "path": marker}),
            snapshot(onedrive={"sync_state": "pending", "tenant_id": marker}),
            snapshot(teams={"variant": "new", "issue": "missing_chat", "username": marker}),
            snapshot(windows={"network_state": marker}),
            snapshot(windows={"spooler_state": {"data": marker}}),
            {"schema_version": True}, {"schema_version": "1"}, {},
            [], None, "{}", snapshot(office=[]),
            snapshot(office={"managed": 1}), snapshot(onedrive={"placeholder": "true"}),
            snapshot(outlook={"variant": "New"}), snapshot(office={"installer_type": "C2R"}),
            snapshot(office={"inventory": {"OfficeProductReleaseIds": [None]}}),
            {1: 2, "schema_version": 1},
        ]
        for data in invalid:
            with self.subTest(data_type=type(data).__name__):
                result = analyze_snapshot(data)
                self.assertEqual(result["status"], "blocked")
                self.assertEqual(codes(result), {"ECO-SNAPSHOT-INVALID"})
                exported = json.dumps(result)
                self.assertNotIn(marker, exported)
                self.assertNotIn("AAAAA-BBBBB-CCCCC-DDDDD-EEEEE", exported)

    def test_bounded_inventory_values(self):
        values = ["A" * 1025, ["O365ProPlusRetail"] * 17, {"nested": "O365ProPlusRetail"}]
        for value in values:
            result = analyze_snapshot(snapshot(office={"inventory": {"OfficeProductReleaseIds": value}}))
            self.assertEqual(result["status"], "blocked")

    def test_input_not_mutated_and_no_external_operations(self):
        data = snapshot(office={"installer_type": "click_to_run", "inventory": {
            "OfficePackageVersion": "16.0.10000.10000",
            "OfficeProductReleaseIds": ["O365ProPlusRetail"],
        }}, outlook={"variant": "classic", "issue": "startup"},
            onedrive={"sync_state": "pending"}, teams={"variant": "new", "issue": "missing_chat"})
        before = copy.deepcopy(data)
        def deny(*args, **kwargs):
            raise AssertionError("Unexpected side effect or I/O")
        with patch("os.system", deny), patch("subprocess.run", deny), patch("subprocess.Popen", deny), \
                patch("socket.socket", deny), patch("builtins.open", deny):
            result = analyze_snapshot(data)
        self.assertEqual(data, before)
        self.assertEqual(result["status"], "observed")


if __name__ == "__main__":
    unittest.main()

