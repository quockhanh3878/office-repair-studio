"""Synthetic-only Office/M365/Windows advisor tests."""
from __future__ import annotations

import copy
import json
import unittest
from unittest.mock import patch
from urllib.parse import urlsplit

from m365_windows_advisor import analyze_m365_windows, catalog_records
from office_studio import _validate_advisor_result
from catalog import APPS, ENTRY_KEYS, STATUSES

SECRET = "PRIVATE_TEST_MARKER_765_alice@example.invalid"


def ids(result):
    return {row["code"] for row in result["findings"]}


def snapshot(**sections):
    return {"schema_version": 1, **sections}


def office(**kwargs):
    value = {
        "installer_type": "click_to_run", "product_family": "m365_apps",
        "inventory_state": "complete", "build_consistency": "match",
        "build_band": "v2606_or_later", "management": "personal",
        "configured_channel": "current", "observed_channel": "current",
        "update_state": "reported_current", "update_stage": "none",
        "c2r_service_state": "running", "install_state": "installed",
        "install_count": "one", "repair_history": "not_attempted",
    }
    value.update(kwargs)
    return value


def windows(**kwargs):
    value = {
        "family": "windows11", "servicing": "in_support", "update_state": "reported_current",
        "update_stage": "none", "reboot_state": "no_pending", "disk_state": "adequate",
        "network_state": "reachable", "clock_state": "normal",
    }
    value.update(kwargs)
    return value


def identity(**kwargs):
    value = {"sign_in_state": "signed_in", "activation_state": "activated",
             "license_assignment": "assigned", "subscription_state": "active",
             "licensing_mode": "user_based", "browser_sign_in": "works", "account_match": "confirmed"}
    value.update(kwargs)
    return value


def symptom(**kwargs):
    value = {
        "app": "excel", "primary": "startup_crash", "scope": "multiple_files",
        "blank_result": "fails", "safe_mode_result": "fails", "occurrence": "repeated",
        "fault_category": "none", "reported_after_update": False, "crash_count": 2,
    }
    value.update(kwargs)
    return value


def printing(**kwargs):
    value = {"scope": "office_only", "other_app_result": "works",
             "test_page_result": "works", "spooler_state": "running",
             "queue_state": "empty", "printer_context": "local"}
    value.update(kwargs)
    return value


def addin(**kwargs):
    value = {"kind": "web", "state": "loading_error", "webview2_runtime": "missing",
             "webview2_compatibility": "confirmed_compatible", "surface": "web_addin"}
    value.update(kwargs)
    return value


class AdvisorTest(unittest.TestCase):
    def analyze(self, data):
        result = analyze_m365_windows(data)
        self.assertEqual(set(result), {"status", "findings", "metadata", "limitations"})
        _validate_advisor_result("m365-windows", result)
        self.assertEqual(result["metadata"]["verification"], "NOT_VERIFIED")
        self.assertNotIn(SECRET, json.dumps(result))
        self.assertEqual(len(ids(result)), len(result["findings"]))
        return result

    def test_representative_cli_contract_and_channel_transition(self):
        result = self.analyze(snapshot(
            office={"installer_type": "click_to_run", "product_family": "m365_apps",
                    "inventory_state": "complete", "management": "managed",
                    "configured_channel": "semi_annual_enterprise", "observed_channel": "monthly_enterprise",
                    "build_band": "v2606_or_later", "update_state": "failed"},
            windows={"family": "windows11", "disk_state": "adequate"},
            symptom={"app": "excel", "primary": "startup_crash", "scope": "multiple_files",
                     "blank_result": "fails", "safe_mode_result": "fails"},
        ))
        self.assertEqual(result["status"], "partial")
        self.assertEqual(ids(result), {"M365A-CHANNEL-TRANSITION", "M365A-UPDATE-STAGE",
                                       "WINA-WU-OFFICE-DISTINCT", "M365A-REPAIR-GATE"})
        self.assertEqual(result["metadata"]["change_gate"], "admin_review_required")

    def test_empty_missing_context_is_partial_not_healthy(self):
        for data in (snapshot(), snapshot(office={}), snapshot(identity={})):
            result = self.analyze(data)
            self.assertEqual(result["status"], "partial")
            self.assertIn("M365A-INPUT-INCOMPLETE", ids(result))

    def test_unsupported_schema_no_nested_interpretation_or_echo(self):
        result = self.analyze({"schema_version": 2, "office": {"account": SECRET}})
        self.assertEqual(result["status"], "unsupported")
        self.assertEqual(ids(result), {"M365A-SCHEMA-UNSUPPORTED"})

    def test_invalid_versions_block_including_bool_and_huge(self):
        for value in (None, True, False, "1", 1.0, -1, 0, 10**1000):
            with self.subTest(value_type=type(value)):
                result = self.analyze({"schema_version": value})
                self.assertEqual(result["status"], "blocked")
                self.assertEqual(ids(result), {"M365A-SNAPSHOT-INVALID"})

    def test_unknown_root_or_nested_field_privacy(self):
        cases = [
            {**snapshot(), "account": SECRET},
            snapshot(identity={"email": SECRET}),
            snapshot(office={"registry_path": r"C:\Users\private\profile"}),
            snapshot(symptom={"raw_error": SECRET}),
            snapshot(printing={"printer_name": SECRET}),
            snapshot(windows={"device_id": "01234567-89ab-cdef-0123-456789abcdef"}),
            snapshot(addin={"url": "https://example.invalid/private"}),
        ]
        for data in cases:
            with self.subTest(keys=list(data)):
                result = self.analyze(data)
                self.assertEqual(result["status"], "blocked")
                self.assertEqual(result["metadata"]["sections_supplied"], [])
                self.assertEqual(ids(result), {"M365A-SNAPSHOT-INVALID"})

    def test_unknown_field_names_never_echoed(self):
        data = snapshot(office={SECRET: "bogus"})
        result = self.analyze(data)
        self.assertEqual(result["status"], "blocked")
        self.assertNotIn("bogus", json.dumps(result))

    def test_enum_value_cannot_hide_private_data_or_actual_versions(self):
        for data in (
            snapshot(office={"product_family": SECRET}),
            snapshot(office={"build_band": "16.0.19725.20170"}),
            snapshot(office={"installer_type": "CLICK_TO_RUN"}),
            snapshot(identity={"account_match": "alice"}),
            snapshot(windows={"network_state": "https://example.invalid"}),
            snapshot(symptom={"fault_category": r"C:\private\module.dll"}),
            snapshot(printing={"spooler_state": "stopped\nSECRET"}),
        ):
            result = self.analyze(data)
            self.assertEqual(result["status"], "blocked")
            self.assertNotIn("16.0.19725.20170", json.dumps(result))

    def test_malformed_objects_deep_cycle_and_large_values(self):
        nested = {}
        nested["primary"] = nested
        for data in (None, [], "text", snapshot(office=[]), snapshot(symptom=nested),
                     snapshot(identity={"browser_sign_in": ["works"]}),
                     snapshot(office={"installer_type": "x" * 200_000}),
                     snapshot(office={f"x{i}": "x" for i in range(300)}),
                     {"schema_version": 1, **{f"x{i}": "x" for i in range(300)}}):
            result = self.analyze(data)
            self.assertEqual(result["status"], "blocked")

    def test_strict_boolean_and_bounded_counter(self):
        for key, value in (("reported_after_update", 1), ("reported_after_update", "false"),
                           ("crash_count", True), ("crash_count", -1),
                           ("crash_count", 1001), ("crash_count", 10**1000),
                           ("crash_count", 2.0), ("crash_count", "2")):
            result = self.analyze(snapshot(symptom={key: value}))
            self.assertEqual(result["status"], "blocked")
        result = self.analyze(snapshot(symptom={"crash_count": 1000}))
        self.assertNotIn("1000", json.dumps(result))

    def test_click_to_run_inventory_telemetry_only_no_quick_repair(self):
        result = self.analyze(snapshot(office=office(inventory_state="telemetry_only"),
                                       windows=windows(), symptom=symptom()))
        self.assertIn("M365A-INVENTORY-AUTHORITY", ids(result))
        self.assertIn("M365A-REPAIR-GATE", ids(result))
        self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_click_to_run_telemetry_discrepancy_not_proof_update_failure(self):
        result = self.analyze(snapshot(office=office(build_consistency="different")))
        self.assertIn("M365A-INVENTORY-AUTHORITY", ids(result))
        self.assertNotIn("M365A-UPDATE-STAGE", ids(result))

    def test_installer_conflict_suppresses_msi_or_c2r_repair(self):
        result = self.analyze(snapshot(office=office(installer_type="msi"),
                                       windows=windows(), symptom=symptom()))
        self.assertIn("M365A-INSTALLER-CONTEXT", ids(result))
        self.assertIn("M365A-REPAIR-GATE", ids(result))
        self.assertNotIn("M365A-REPAIR-MSI", ids(result))
        self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_channel_pair_needs_correct_direction_supported_band_and_inventory(self):
        for kwargs in (
            {"configured_channel": "monthly_enterprise", "observed_channel": "semi_annual_enterprise"},
            {"configured_channel": "semi_annual_enterprise", "observed_channel": "monthly_enterprise",
             "build_band": "v2101_to_pre2606"},
            {"configured_channel": "semi_annual_enterprise", "observed_channel": "monthly_enterprise",
             "inventory_state": "telemetry_only"},
            {"configured_channel": "current", "observed_channel": "monthly_enterprise"},
        ):
            with self.subTest(kwargs=kwargs):
                result = self.analyze(snapshot(office=office(**kwargs)))
                self.assertIn("M365A-CHANNEL-POLICY", ids(result))
                self.assertNotIn("M365A-CHANNEL-TRANSITION", ids(result))

    def test_perpetual_subscription_channel_context_requires_review(self):
        result = self.analyze(snapshot(office=office(product_family="office_ltsc_2024",
                                                   configured_channel="current", observed_channel="current")))
        self.assertIn("M365A-CHANNEL-POLICY", ids(result))

    def test_update_stage_c2r_service_and_windows_distinct(self):
        result = self.analyze(snapshot(
            office=office(update_state="failed", update_stage="download", c2r_service_state="stopped"),
            windows=windows(update_state="reported_current"),
        ))
        self.assertIn("M365A-UPDATE-STAGE", ids(result))
        self.assertIn("M365A-C2R-STATE", ids(result))
        self.assertIn("WINA-WU-OFFICE-DISTINCT", ids(result))
        self.assertNotIn("WINA-WU-REVIEW", ids(result))
        ev = next(f["evidence"] for f in result["findings"] if f["code"] == "M365A-UPDATE-STAGE")
        self.assertTrue(ev["download_stage"])

    def test_windows_update_failed_office_current_distinct(self):
        result = self.analyze(snapshot(office=office(), windows=windows(update_state="failed", update_stage="apply")))
        self.assertIn("WINA-WU-REVIEW", ids(result))
        self.assertIn("WINA-WU-OFFICE-DISTINCT", ids(result))
        self.assertNotIn("M365A-UPDATE-STAGE", ids(result))

    def test_update_pending_and_paused_not_failure(self):
        for state in ("pending", "paused"):
            result = self.analyze(snapshot(office=office(update_state=state,
                                                         c2r_service_state="stopped")))
            self.assertIn("M365A-UPDATE-PENDING", ids(result))
            self.assertNotIn("M365A-C2R-STATE", ids(result))

    def test_install_failure_or_multiple_installations_review(self):
        result = self.analyze(snapshot(office=office(install_state="failed", install_count="multiple")))
        self.assertIn("M365A-INSTALL-REVIEW", ids(result))

    def test_old_office_family_lifecycle_not_inferred_for_2024(self):
        for family in ("office_2016", "office_2019", "office_2021", "office_ltsc_2021", "older"):
            self.assertIn("M365A-LEGACY-LIFECYCLE", ids(self.analyze(snapshot(office=office(product_family=family)))))
        self.assertNotIn("M365A-LEGACY-LIFECYCLE",
                         ids(self.analyze(snapshot(office=office(product_family="office_ltsc_2024",
                                                                  configured_channel="perpetual", observed_channel="perpetual")))))

    def test_windows10_m365_lifecycle_specific_not_claim_whole_os_supported(self):
        result = self.analyze(snapshot(office=office(), windows=windows(family="windows10", servicing="esu")))
        self.assertIn("WINA-WIN10-M365-LIFECYCLE", ids(result))
        self.assertIn("2608", json.dumps(result))
        self.assertIn("2028", json.dumps(result))
        self.assertNotIn("WINA-WIN10-M365-LIFECYCLE", ids(self.analyze(snapshot(
            office=office(product_family="office_2024"), windows=windows(family="windows10")))))

    def test_server_support_matrix_specific(self):
        for family in ("server_2016", "server_2019", "server_2022", "server_2025"):
            self.assertIn("WINA-SERVER-MATRIX", ids(self.analyze(snapshot(office=office(), windows=windows(family=family)))))

    def test_single_file_blank_works_no_suite_repair(self):
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(primary="opening_file", scope="single_file",
                                                       blank_result="works", safe_mode_result="not_tested")))
        self.assertIn("M365A-DOCUMENT-ISOLATION", ids(result))
        self.assertFalse(any(code.startswith("M365A-REPAIR-") for code in ids(result)))

    def test_safe_mode_works_suspect_addin_not_suite_repair(self):
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(safe_mode_result="works")))
        self.assertIn("M365A-SAFE-MODE-REVIEW", ids(result))
        self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_new_outlook_safe_mode_result_not_classic_office(self):
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(app="outlook_new", safe_mode_result="works")))
        self.assertIn("M365A-SAFE-MODE-CONTEXT", ids(result))
        self.assertNotIn("M365A-SAFE-MODE-REVIEW", ids(result))

    def test_severe_app_scope_contradiction_or_incomplete_context(self):
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(scope="single_file", blank_result="fails")))
        self.assertIn("M365A-SYMPTOM-CONFLICT", ids(result))
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(occurrence="repeated", crash_count=0)))
        self.assertIn("M365A-SYMPTOM-CONFLICT", ids(result))
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(safe_mode_result="not_tested")))
        self.assertIn("M365A-CRASH-CONTEXT", ids(result))
        self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_crash_after_update_correlation_not_definite(self):
        result = self.analyze(snapshot(symptom=symptom(reported_after_update=True,
                                                       fault_category="graphics",
                                                       safe_mode_result="not_tested")))
        self.assertIn("M365A-CRASH-CORRELATION", ids(result))
        self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_cross_app_crash_routes_windows_not_office_repair(self):
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       symptom=symptom(scope="other_apps_too")))
        self.assertIn("WINA-CROSSAPP-CRASH", ids(result))
        self.assertFalse(any(code.startswith("M365A-REPAIR-") for code in ids(result)))

    def test_quick_repair_advice_only_after_context_and_guards(self):
        result = self.analyze(snapshot(office=office(), windows=windows(), symptom=symptom()))
        self.assertIn("M365A-REPAIR-C2R-QUICK", ids(result))
        self.assertNotIn("M365A-REPAIR-C2R-ONLINE", ids(result))
        self.assertEqual(result["metadata"]["change_gate"], "review_only")

    def test_online_repair_requires_failed_quick_connected_and_activation_evidence(self):
        good = snapshot(office=office(repair_history="quick_failed"), windows=windows(),
                        symptom=symptom(), identity=identity())
        result = self.analyze(good)
        self.assertIn("M365A-REPAIR-C2R-ONLINE", ids(result))
        for altered in (snapshot(office=office(repair_history="quick_failed"), windows=windows(),
                                 symptom=symptom()),
                        snapshot(office=office(repair_history="quick_failed"), windows=windows(network_state="offline"),
                                 symptom=symptom(), identity=identity()),
                        snapshot(office=office(repair_history="quick_failed"), windows=windows(),
                                 symptom=symptom(), identity=identity(activation_state="unlicensed"))):
            out = self.analyze(altered)
            self.assertNotIn("M365A-REPAIR-C2R-ONLINE", ids(out))
            self.assertIn("M365A-REPAIR-GATE", ids(out))

    def test_quick_or_online_completed_is_not_verified(self):
        for history in ("quick_completed", "online_completed", "online_failed"):
            result = self.analyze(snapshot(office=office(repair_history=history), windows=windows(),
                                           symptom=symptom()))
            self.assertIn("M365A-REPAIR-RESULT", ids(result))
            self.assertNotIn("M365A-REPAIR-C2R-ONLINE", ids(result))
            self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_msi_and_store_branches_do_not_suggest_c2r(self):
        for installer, expected in (("msi", "M365A-REPAIR-MSI"), ("store", "M365A-REPAIR-STORE")):
            result = self.analyze(snapshot(office=office(installer_type=installer, inventory_state="not_applicable",
                                                        product_family="office_2024"),
                                           windows=windows(), symptom=symptom()))
            self.assertIn(expected, ids(result))
            self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_managed_unknown_or_low_unstable_disk_gates_repair(self):
        for data in (
            snapshot(office=office(management="managed"), windows=windows(), symptom=symptom()),
            snapshot(office=office(management="unknown"), windows=windows(), symptom=symptom()),
            snapshot(office=office(), windows=windows(disk_state="low"), symptom=symptom()),
            snapshot(office=office(), windows=windows(disk_state="unstable"), symptom=symptom()),
            snapshot(office=office(), windows=windows(reboot_state="pending"), symptom=symptom()),
            snapshot(office=office(), windows=windows(disk_state="unknown"), symptom=symptom()),
        ):
            result = self.analyze(data)
            self.assertIn("M365A-REPAIR-GATE", ids(result))
            self.assertNotIn("M365A-REPAIR-C2R-QUICK", ids(result))

    def test_storage_and_restart_flags(self):
        result = self.analyze(snapshot(windows=windows(disk_state="unstable", reboot_state="pending")))
        self.assertEqual(result["metadata"]["change_gate"], "storage_review_required")
        self.assertIn("WINA-STORAGE-GUARD", ids(result))
        self.assertIn("WINA-PENDING-RESTART", ids(result))

    def test_signin_and_activation_independent(self):
        result = self.analyze(snapshot(identity=identity(sign_in_state="signed_in", activation_state="unlicensed")))
        self.assertIn("M365A-LICENSE-REVIEW", ids(result))
        self.assertNotIn("M365A-SIGNIN-LOCAL", ids(result))
        result = self.analyze(snapshot(identity=identity(sign_in_state="prompt_loop", activation_state="activated")))
        self.assertIn("M365A-SIGNIN-LOCAL", ids(result))
        self.assertNotIn("M365A-LICENSE-REVIEW", ids(result))

    def test_user_based_license_not_assigned_or_expired(self):
        for kwargs in ({"license_assignment": "not_assigned"}, {"subscription_state": "expired"}):
            result = self.analyze(snapshot(identity=identity(activation_state="unlicensed", **kwargs)))
            self.assertIn("M365A-LICENSE-REVIEW", ids(result))

    def test_mode_unknown_or_mismatch_not_assume_user_license(self):
        result = self.analyze(snapshot(identity=identity(licensing_mode="device_based",
                                                        license_assignment="not_assigned",
                                                        activation_state="error")))
        self.assertIn("M365A-LICENSE-MODE", ids(result))
        result = self.analyze(snapshot(identity=identity(licensing_mode="unknown",
                                                        license_assignment="not_assigned",
                                                        activation_state="unknown")))
        self.assertIn("M365A-LICENSE-MODE", ids(result))
        self.assertNotIn("M365A-LICENSE-REVIEW", ids(result))
        result = self.analyze(snapshot(identity=identity(activation_state="activated",
                                                        license_assignment="not_assigned")))
        self.assertIn("M365A-LICENSE-MODE", ids(result))
        self.assertNotIn("M365A-LICENSE-REVIEW", ids(result))

    def test_browser_signin_failure_not_wam_diagnosis(self):
        result = self.analyze(snapshot(identity=identity(sign_in_state="need_password", browser_sign_in="fails")))
        self.assertIn("M365A-SIGNIN-REVIEW", ids(result))
        self.assertNotIn("M365A-SIGNIN-LOCAL", ids(result))

    def test_connectivity_and_clock_correlation_safe(self):
        result = self.analyze(snapshot(identity=identity(activation_state="error"),
                                       windows=windows(network_state="tls_error", clock_state="suspect")))
        self.assertIn("M365A-CONNECTIVITY-CLOCK", ids(result))
        rec = next(f["recommendation"] for f in result["findings"] if f["code"] == "M365A-CONNECTIVITY-CLOCK")
        self.assertIn("không bỏ xác thực TLS", rec)

    def test_supported_webview_runtime_relevant_not_assume_browser(self):
        result = self.analyze(snapshot(office=office(), windows=windows(), addin=addin()))
        self.assertIn("M365A-WEBVIEW2-RUNTIME", ids(result))
        self.assertNotIn("M365A-WEBVIEW2-CONTEXT", ids(result))

    def test_webview_missing_but_context_unknown_or_older_different(self):
        for data in (snapshot(addin=addin()),
                     snapshot(office=office(build_band="before_2101"), windows=windows(), addin=addin()),
                     snapshot(office=office(), windows=windows(), addin=addin(webview2_compatibility="unknown"))):
            result = self.analyze(data)
            self.assertIn("M365A-WEBVIEW2-CONTEXT", ids(result))
            self.assertNotIn("M365A-WEBVIEW2-RUNTIME", ids(result))

    def test_present_webview_runtime_not_proof_of_healthy_or_failed(self):
        result = self.analyze(snapshot(office=office(), windows=windows(),
                                       addin=addin(webview2_runtime="present")))
        self.assertIn("M365A-WEBVIEW2-CONTEXT", ids(result))
        self.assertNotIn("M365A-WEBVIEW2-RUNTIME", ids(result))

    def test_com_vsto_issue_not_webview_problem(self):
        for kind in ("com", "vsto"):
            result = self.analyze(snapshot(office=office(), windows=windows(),
                                           addin=addin(kind=kind, surface="none", state="crashes")))
            self.assertIn("M365A-ADDIN-TYPE", ids(result))
            self.assertNotIn("M365A-WEBVIEW2-RUNTIME", ids(result))

    def test_policy_blocked_addin_does_not_tell_to_install_bypass(self):
        result = self.analyze(snapshot(office=office(), windows=windows(), addin=addin(state="blocked_by_policy")))
        self.assertIn("M365A-ADDIN-POLICY", ids(result))
        self.assertNotIn("M365A-WEBVIEW2-RUNTIME", ids(result))

    def test_print_scope_office_only_windows_test_works_no_spooler(self):
        result = self.analyze(snapshot(printing=printing()))
        self.assertIn("WINA-PRINT-SCOPE", ids(result))
        self.assertNotIn("WINA-SPOOLER-REVIEW", ids(result))

    def test_print_conflicting_scope_no_definite_root_cause(self):
        result = self.analyze(snapshot(printing=printing(scope="office_only", other_app_result="fails")))
        self.assertIn("WINA-PRINT-CONFLICT", ids(result))
        self.assertEqual(result["status"], "partial")

    def test_spooler_and_queue_shared_do_not_mutate(self):
        result = self.analyze(snapshot(printing=printing(scope="all_apps", other_app_result="fails",
                                                        spooler_state="crashing", queue_state="stuck",
                                                        printer_context="shared")))
        self.assertIn("WINA-SPOOLER-REVIEW", ids(result))
        self.assertIn("WINA-PRINT-QUEUE", ids(result))
        evidence = next(f["evidence"] for f in result["findings"] if f["code"] == "WINA-PRINT-QUEUE")
        self.assertTrue(evidence["shared_printer_reported"])

    def test_no_rule_does_not_attest_health(self):
        result = self.analyze(snapshot(office=office(), windows=windows(), identity=identity()))
        self.assertEqual(result["status"], "partial")
        self.assertIn("M365A-NO-MATCH", ids(result))

    def test_full_allowlisted_snapshot_can_be_observed_not_verified(self):
        result = self.analyze(snapshot(office=office(), windows=windows(), identity=identity(),
                                       symptom=symptom(), addin=addin(kind="none", state="works",
                                           surface="none", webview2_runtime="present"),
                                       printing=printing(scope="none")))
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["verification"], "NOT_VERIFIED")

    def test_catalog_entries_unique_valid_schema_official_urls(self):
        records = catalog_records()
        self.assertGreaterEqual(len(records), 40)
        self.assertEqual(len({e["id"] for e in records}), len(records))
        for item in records:
            self.assertEqual(set(item), ENTRY_KEYS)
            self.assertIn(item["app"], APPS)
            self.assertIn(item["status"], STATUSES)
            self.assertEqual(item["status"], "advisory")
            self.assertEqual(item["native_validation"], "NOT_RUN")
            self.assertIs(item["auto_repair"], False)
            self.assertTrue(item["id"].startswith(("M365A-", "WINA-")))
            self.assertLessEqual(len(item["id"]), 41)
            self.assertLessEqual(len(item["title"]), 240)
            self.assertLessEqual(len(item["scope"]), 600)
            self.assertTrue(1 <= len(item["sources"]) <= 8)
            for ref in item["sources"]:
                p = urlsplit(ref["url"])
                self.assertEqual(p.scheme, "https")
                self.assertIn(p.netloc, ("learn.microsoft.com", "support.microsoft.com"))
                self.assertFalse(p.query or p.fragment)
                self.assertEqual(ref["kind"], "microsoft-primary")
        records[0]["title"] = SECRET
        self.assertNotIn(SECRET, json.dumps(catalog_records()))

    def test_no_io_no_mutation_deterministic(self):
        data = snapshot(office=office(), windows=windows(), identity=identity(), symptom=symptom())
        before = copy.deepcopy(data)
        with patch("builtins.open", side_effect=AssertionError("No filesystem")), \
             patch("socket.socket", side_effect=AssertionError("No network")), \
             patch("subprocess.Popen", side_effect=AssertionError("No process")), \
             patch("os.system", side_effect=AssertionError("No system commands")):
            first = self.analyze(data)
            second = self.analyze(data)
        self.assertEqual(first, second)
        self.assertEqual(data, before)
        self.assertTrue(ids(first).issubset({item["id"] for item in catalog_records()}))


if __name__ == "__main__":
    unittest.main()
