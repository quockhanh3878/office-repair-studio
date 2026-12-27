"""Synthetic-only decision/contract/privacy tests for Outlook + OneDrive advisor."""
from __future__ import annotations

import copy
import json
import unittest
from collections import Counter
from unittest.mock import patch
from urllib.parse import urlsplit

from outlook_onedrive_advisor import (
    analyze_outlook_onedrive as analyze, catalog_records, SCHEMA, RULES, SOURCES,
)


def ol(**kwargs):
    return dict(variant="classic", account_kind="exchange_online", issue="none", **kwargs)


def od(**kwargs):
    return dict(platform="windows", account_kind="work_school", scope="onedrive",
                sync_state="up_to_date", **kwargs)


def result(outlook=None, onedrive=None):
    payload = {"schema_version": 1}
    if outlook is not None:
        payload["outlook"] = outlook
    if onedrive is not None:
        payload["onedrive"] = onedrive
    return analyze(payload)


def codes(r):
    return {f["code"] for f in r["findings"]}


def O(**fields):
    base = {"variant": "classic", "account_kind": "exchange_online", "issue": "none"}
    base.update(fields)
    return base


def D(**fields):
    base = {"platform": "windows", "account_kind": "work_school", "scope": "onedrive",
            "sync_state": "up_to_date"}
    base.update(fields)
    return base


class ContractPrivacyTests(unittest.TestCase):
    def test_no_sections_and_no_match_do_not_claim_health(self):
        self.assertEqual(result()["status"], "partial")
        self.assertEqual(codes(result()), {"OOD-SNAPSHOT-EMPTY"})
        r = result(O(), D())
        self.assertEqual(r["status"], "observed")
        self.assertEqual(codes(r), {"OOD-NO-RULE-MATCH"})
        self.assertIn("Không kết luận", r["findings"][0]["recommendation"])

    def test_invalid_schema_and_types(self):
        cases = [None, [], True, {}, {"schema_version": True},
                 {"schema_version": "1"}, {"schema_version": 1.0},
                 {"schema_version": 1, "outlook": []},
                 {"schema_version": 1, "onedrive": {"scope": True}},
                 {"schema_version": 1, "outlook": {"unsynced_changes": 1}},
                 {"schema_version": 1, "onedrive": {"manual_secret": "SECRET"}},
                 {"schema_version": 1, "outlook": {"issue": "arbitrary"}},
                 {"schema_version": 1, "onedrive": {"error_code": "0xDEADBEEF"}},
                 {"schema_version": 1, "outlook": {"data_file_type": {"x": "pst"}}},
                 {"schema_version": 1, "outlook": {"issue": "x" * 100000}},
                 {"schema_version": 1, "outlook": {1: "bad"}},
                 {"schema_version": 1, "onedrive": {"unsynced_changes": None}},
                 {"schema_version": 1, "outlook": {"connection_state": float("nan")}},
                 {"schema_version": 1, "other": True}]
        for case in cases:
            with self.subTest(type=type(case).__name__):
                r = analyze(case)
                self.assertEqual(r["status"], "blocked")
                self.assertEqual(codes(r), {"OOD-SNAPSHOT-INVALID"})
                self.assertEqual(r["metadata"]["sections_supplied"], [])

    def test_schema_unsupported_no_value_or_nested_data_echo(self):
        r = analyze({"schema_version": 999999, "outlook": {
                        "token": "UNIQUE-PRIVATE-SECRET", "account": "secret@example.invalid"}})
        self.assertEqual(r["status"], "unsupported")
        self.assertEqual(codes(r), {"OOD-SCHEMA-UNSUPPORTED"})
        serial = json.dumps(r, ensure_ascii=False)
        for bad in ("999999", "UNIQUE-PRIVATE-SECRET", "secret@example.invalid"):
            self.assertNotIn(bad, serial)

    def test_privacy_cannot_roundtrip_paths_subjects_secrets_or_raw_errors(self):
        bad_values = [r"C:\Users\PrivatePerson\very-secret.pst",
                      "owner@private.example", "eyJ-unique-secret-token",
                      "Subject: private document", "https://tenant.private.example/path",
                      "private|raw error"]
        for value in bad_values:
            for sec, field in (("outlook","account_kind"), ("onedrive","error_code"), ("outlook","profile_state")):
                payload={"schema_version":1,sec:{field:value}}
                r=analyze(payload)
                self.assertEqual(r["status"],"blocked")
                self.assertNotIn(value,json.dumps(r,ensure_ascii=False))
            r=analyze({"schema_version":1,"onedrive":{value:True}})
            self.assertEqual(r["status"],"blocked")
            self.assertNotIn(value,json.dumps(r,ensure_ascii=False))
        for malicious in ("mailbox_id","account","path","token","log","raw_error","mail_subject","tenant_id"):
            r=analyze({"schema_version":1,"outlook":{malicious:"PRIVATE"}})
            self.assertEqual(r["status"],"blocked")
            self.assertNotIn("PRIVATE",json.dumps(r,ensure_ascii=False))

    def test_dict_subclass_rejected_no_custom_get_or_iter(self):
        class Evil(dict):
            def get(self,*args): raise AssertionError("must not call")
            def __iter__(self): raise AssertionError("must not iterate")
        self.assertEqual(analyze(Evil(schema_version=1))["status"],"blocked")
        self.assertEqual(analyze({"schema_version":1,"outlook":Evil(issue="search")})["status"],"blocked")

    def test_no_io_and_no_mutation(self):
        x={"schema_version":1,"outlook":O(issue="data_file",data_file_type="pst",
             data_file_location="local",pst_backup_state="none"),"onedrive":D(sync_state="conflict",
             conflict_state="present",unsynced_changes=True,cloud_copy_confirmed=False)}
        before=copy.deepcopy(x)
        with patch("builtins.open",side_effect=AssertionError("must not open")), \
             patch("socket.socket",side_effect=AssertionError("must not connect")), \
             patch("subprocess.Popen",side_effect=AssertionError("must not execute")):
            r=analyze(x)
        self.assertEqual(x,before)
        self.assertEqual(r["status"],"observed")
        self.assertTrue({"OUTA-PST-HOLD","ODVA-CONFLICT-HOLD","ODVA-LOCAL-CHANGES-HOLD"} <= codes(r))

    def test_output_contract_and_fresh_copies(self):
        r=result(O(issue="data_file",data_file_type="pst",data_file_location="local"))
        self.assertEqual(set(r),{"status","findings","metadata","limitations"})
        self.assertEqual(r["metadata"]["verification"],"NOT_VERIFIED")
        self.assertEqual(r["metadata"]["native_validation"],"NOT_RUN")
        self.assertIs(r["metadata"]["auto_repair"],False)
        self.assertEqual(r["metadata"]["modified_files"],0)
        for f in r["findings"]:
            self.assertEqual(set(f),{"code","severity","message","recommendation","evidence"})
            self.assertIn(f["severity"],("high","warning","info"))
            self.assertEqual(f["evidence"]["native_validation"],"NOT_RUN")
            self.assertIn(f["evidence"]["action_class"],("hold","diagnose_only"))
        t=r["findings"][0]["evidence"]["sources"]
        t.append("https://bad.local")
        self.assertNotIn("https://bad.local",json.dumps(result(O(issue="data_file",data_file_type="pst",data_file_location="local"))))

    def test_catalog_and_sources_match_existing_entry_contract(self):
        from catalog import ENTRY_KEYS, APPS, _valid_url
        records=catalog_records()
        self.assertEqual(len(records),len(RULES))
        self.assertEqual({e["id"] for e in records},set(RULES))
        for e in records:
            self.assertEqual(set(e),ENTRY_KEYS)
            self.assertIn(e["app"],APPS);self.assertEqual(e["status"],"advisory")
            self.assertEqual(e["implementation"],"outlook_onedrive_advisor.py")
            self.assertEqual(e["native_validation"],"NOT_RUN");self.assertIs(e["auto_repair"],False)
            self.assertLessEqual(len(e["id"]),41)
            self.assertLessEqual(len(e["title"]),240)
            self.assertTrue(1<=len(e["symptoms"])<=16)
            self.assertTrue(all(0<len(x)<=100 for x in e["symptoms"]))
            self.assertTrue(1<=len(e["sources"])<=8)
            for source in e["sources"]:
                self.assertTrue(_valid_url(source["url"]))
                self.assertEqual(source["kind"],"microsoft-primary")
        records[0]["sources"].clear()
        self.assertTrue(catalog_records()[0]["sources"])

    def test_no_executable_repair_commands_in_rules(self):
        forbidden=("scanpst.exe", "onedrive.exe /reset", "reg add", "reg delete",
                   "remove-item", "del /f", "enable-tlsciphersuite", "outlook.exe /safe",
                   "set-mailbox ", "netsh ", "powershell -", "taskkill")
        for rule in RULES.values():
            text=(rule.message+" "+rule.recommendation).lower()
            for token in forbidden:
                self.assertNotIn(token,text)


class OutlookTests(unittest.TestCase):
    def test_classic_cached_search_old_items_vs_index(self):
        r=result(O(issue="search",cached_mode="cached_exchange",cache_window="limited",
                   indexing_state="pending",search_scope="current_folder",search_result="old_items_missing"))
        self.assertTrue({"OUTA-CLASSIC-SEARCH-INDEX","OUTA-CACHE-LIMIT","OUTA-SEARCH-SCOPE"}<=codes(r))
        self.assertNotIn("OUTA-NEW-SEARCH",codes(r))
        self.assertEqual(r["status"],"observed")

    def test_classic_online_not_local_index_claim(self):
        r=result(O(issue="search",cached_mode="online_exchange",indexing_state="pending",
                   search_scope="all_folders",search_result="no_results"))
        self.assertIn("OUTA-CLASSIC-ONLINE-SEARCH",codes(r))
        self.assertNotIn("OUTA-CLASSIC-SEARCH-INDEX",codes(r))
        self.assertNotIn("OUTA-CACHE-LIMIT",codes(r))

    def test_new_search_version_isolated_even_conflicting_index(self):
        r=result(O(variant="new",issue="search",cached_mode="cached_exchange",
                   indexing_state="pending",profile_state="suspected",addin_state="suspected",
                   search_scope="current_folder",search_result="old_items_missing",offline_access="enabled",
                   network_state="offline"))
        self.assertEqual(r["status"],"partial")
        self.assertTrue({"OUTA-NEW-SEARCH","OUTA-NEW-OFFLINE-LIMIT","OUTA-METADATA-CONFLICT","OUTA-NEW-PROFILE-REVIEW"}<=codes(r))
        self.assertFalse(any(c.startswith("OUTA-CLASSIC-") for c in codes(r)))
        self.assertNotIn("OUTA-CACHE-LIMIT",codes(r))

    def test_ambiguous_client_never_run_classic_branch(self):
        for variant in ("both","unknown"):
            r=result(O(variant=variant,issue="search",indexing_state="disabled",
                       addin_state="suspected",profile_state="suspected"))
            self.assertEqual(r["status"],"partial")
            self.assertIn("OUTA-VARIANT-AMBIGUOUS",codes(r))
            self.assertFalse(any(c.startswith("OUTA-CLASSIC-") for c in codes(r)))

    def test_cache_mode_pop_and_classic_new_offline_mismatch(self):
        for x in [O(account_kind="pop",issue="search",cached_mode="cached_exchange",cache_window="limited",
                    indexing_state="pending",search_scope="current_folder",search_result="old_items_missing"),
                  O(issue="search",offline_access="enabled",indexing_state="pending",
                    search_scope="current_folder",search_result="old_items_missing")]:
            r=result(x)
            self.assertEqual(r["status"],"partial")
            self.assertIn("OUTA-METADATA-CONFLICT",codes(r))
            self.assertNotIn("OUTA-CACHE-LIMIT",codes(r))

    def test_pst_backup_and_ost_unsynced_distinct(self):
        r=result(O(issue="data_file",account_kind="pop",data_file_type="pst",
                   data_file_location="local",pst_backup_state="none"))
        self.assertIn("OUTA-PST-HOLD",codes(r))
        self.assertNotIn("OUTA-OST-REVIEW",codes(r))
        r=result(O(issue="data_file",data_file_type="both",data_file_location="local",
                   pst_backup_state="verified",unsynced_changes=True,server_copy_confirmed=True))
        self.assertTrue({"OUTA-PST-REVIEW","OUTA-OST-HOLD","OUTA-UNSYNCED-HOLD"}<=codes(r))
        self.assertNotIn("OUTA-OST-REVIEW",codes(r))

    def test_ost_review_only_both_flags_explicit(self):
        for fields in ({},{"unsynced_changes":False},{"server_copy_confirmed":True},
                       {"unsynced_changes":True,"server_copy_confirmed":True},
                       {"unsynced_changes":False,"server_copy_confirmed":False}):
            r=result(O(issue="data_file",data_file_type="ost",data_file_location="local",**fields))
            self.assertIn("OUTA-OST-HOLD",codes(r))
        r=result(O(issue="data_file",data_file_type="ost",data_file_location="local",
                   unsynced_changes=False,server_copy_confirmed=True))
        self.assertIn("OUTA-OST-REVIEW",codes(r))
        self.assertNotIn("OUTA-OST-HOLD",codes(r))

    def test_ost_safe_review_not_in_new_or_pop(self):
        for fields in ({"variant":"new"},{"account_kind":"pop"},{"variant":"both"}):
            r=result(O(issue="data_file",data_file_type="ost",data_file_location="local",
                       unsynced_changes=False,server_copy_confirmed=True,**fields))
            self.assertIn("OUTA-OST-HOLD",codes(r))
            self.assertNotIn("OUTA-OST-REVIEW",codes(r))

    def test_web_not_comparable_for_local_pst_and_online_new_no_offline_claim(self):
        r=result(O(issue="search",data_file_type="pst",web_result="works",
                   search_scope="archive",search_result="old_items_missing",pst_backup_state="verified"))
        self.assertNotIn("OUTA-LOCAL-REVIEW",codes(r))
        r=result(O(variant="new",issue="search",offline_access="enabled",
                   search_scope="current_mailbox",search_result="old_items_missing",
                   network_state="reachable",connection_state="connected"))
        self.assertIn("OUTA-NEW-SEARCH",codes(r))
        self.assertNotIn("OUTA-NEW-OFFLINE-LIMIT",codes(r))

    def test_new_data_file_capability_no_classic_action(self):
        r=result(O(variant="new",issue="data_file",data_file_type="pst",
                   data_file_location="local",pst_backup_state="verified"))
        self.assertIn("OUTA-NEW-DATA-REVIEW",codes(r))
        self.assertIn("OUTA-PST-REVIEW",codes(r))
        self.assertFalse(any(c.startswith("OUTA-CLASSIC-") for c in codes(r)))

    def test_startup_profile_addin_version_and_multiple_not_defect(self):
        r=result(O(issue="startup",profile_state="suspected",addin_state="suspected"))
        self.assertTrue({"OUTA-CLASSIC-STARTUP","OUTA-CLASSIC-PROFILE","OUTA-CLASSIC-ADDIN"}<=codes(r))
        r=result(O(variant="new",issue="startup",profile_state="suspected"))
        self.assertIn("OUTA-NEW-STARTUP",codes(r))
        self.assertNotIn("OUTA-CLASSIC-PROFILE",codes(r))
        r=result(O(profile_state="multiple"))
        self.assertNotIn("OUTA-CLASSIC-PROFILE",codes(r))

    def test_mailbox_quota_vs_disk_and_consumer_cloud(self):
        r=result(O(issue="send_receive",connection_state="connected",mailbox_quota="prohibit_send",local_storage="low"))
        self.assertTrue({"OUTA-QUOTA-SEND","OUTA-LOCAL-STORAGE","OUTA-CONNECTION-REVIEW"}<=codes(r))
        self.assertNotIn("OUTA-QUOTA-SEND-RECEIVE",codes(r))
        r=result(O(account_kind="imap",issue="quota",mailbox_quota="prohibit_send_receive"))
        self.assertIn("OUTA-QUOTA-SCOPE-REVIEW",codes(r))
        self.assertNotIn("OUTA-QUOTA-SEND-RECEIVE",codes(r))
        self.assertEqual(r["status"],"partial")
        r=result(O(account_kind="outlook_com",issue="send_receive",connection_state="connected",
                   mailbox_quota="ok",consumer_cloud_quota="full"))
        self.assertIn("OUTA-CONSUMER-CLOUD-QUOTA",codes(r))
        self.assertNotIn("OUTA-QUOTA-FULL",codes(r))
        r=result(O(issue="send_receive",connection_state="connected",mailbox_quota="ok",consumer_cloud_quota="full"))
        self.assertNotIn("OUTA-CONSUMER-CLOUD-QUOTA",codes(r))
        self.assertIn("OUTA-METADATA-CONFLICT",codes(r))

    def test_web_and_connection_comparison_no_actual_account(self):
        r=result(O(issue="connection",connection_state="signin_required",web_result="works",managed=True))
        self.assertTrue({"OUTA-SIGNIN","OUTA-LOCAL-REVIEW","OUTA-MANAGED","OUTA-CONNECTION-REVIEW"}<=codes(r))
        r=result(O(issue="connection",connection_state="disconnected",web_result="fails",service_status="incident"))
        self.assertTrue({"OUTA-OFFLINE","OUTA-REMOTE-REVIEW"}<=codes(r))

    def test_unknown_type_and_conflicting_no_file_location(self):
        r=result(O(issue="data_file",data_file_type="none",data_file_location="onedrive_or_sharepoint"))
        self.assertIn("OUTA-DATA-TYPE-UNKNOWN",codes(r))
        self.assertIn("OUTA-METADATA-CONFLICT",codes(r))
        self.assertIn("OUTA-DATA-SYNC-FOLDER",codes(r))
        self.assertEqual(r["status"],"partial")


class OneDriveTests(unittest.TestCase):
    def test_syncing_vs_pending_vs_processing(self):
        for state,code in [("syncing","ODVA-SYNCING"),("pending","ODVA-PENDING"),("processing_changes","ODVA-PROCESSING")]:
            r=result(onedrive=D(sync_state=state,unsynced_changes=False,cloud_copy_confirmed=True))
            self.assertIn(code,codes(r))
            self.assertNotIn("ODVA-LOCAL-CHANGES-HOLD",codes(r))
        self.assertEqual(RULES["ODVA-SYNCING"].severity,"info")

    def test_up_to_date_but_unsynced_conflict_preservation(self):
        r=result(onedrive=D(unsynced_changes=True,cloud_copy_confirmed=True,conflict_state="present"))
        self.assertEqual(r["status"],"partial")
        self.assertTrue({"ODVA-METADATA-CONFLICT","ODVA-CONFLICT-HOLD","ODVA-LOCAL-CHANGES-HOLD"}<=codes(r))
        self.assertNotIn("OOD-NO-RULE-MATCH",codes(r))

    def test_ambiguous_cloud_copy_error_holds_without_reset(self):
        for flags in ({},{"unsynced_changes":False},{"cloud_copy_confirmed":False}):
            r=result(onedrive=D(sync_state="error",**flags))
            self.assertTrue({"ODVA-LOCAL-CHANGES-HOLD","ODVA-ERROR-REVIEW"}<=codes(r))
        r=result(onedrive=D(sync_state="error",unsynced_changes=False,cloud_copy_confirmed=True))
        self.assertNotIn("ODVA-LOCAL-CHANGES-HOLD",codes(r))
        self.assertIn("ODVA-ERROR-REVIEW",codes(r))

    def test_exact_error_code_families_and_scope(self):
        cases=[("0x8004de40","ODVA-CLOUD-CONNECT-CODE"),("0x8004de88","ODVA-CLOUD-CONNECT-CODE"),
               ("0x8004de42","ODVA-PROXY-CODE"),("0x8004def7","ODVA-FROZEN-CODE"),
               ("0x8004de85","ODVA-ACCOUNT-MISMATCH"),("0x8004de8a","ODVA-ACCOUNT-MISMATCH"),
               ("0x8007016a","ODVA-FOD-PROVIDER")]
        for code,finding_id in cases:
            with self.subTest(code=code):
                r=result(onedrive=D(sync_state="error",error_code=code,unsynced_changes=False,cloud_copy_confirmed=True))
                self.assertIn(finding_id,codes(r))
        r=result(onedrive=D(sync_state="error",error_code="0x8004def7",cloud_quota="ok",
                            unsynced_changes=False,cloud_copy_confirmed=True))
        self.assertEqual(r["status"],"partial")
        self.assertNotIn("ODVA-CLOUD-QUOTA-FULL",codes(r))

    def test_code_and_category_conflict(self):
        r=result(onedrive=D(sync_state="error",error_code="0x8004de42",error_category="quota",
                            cloud_quota="warning",unsynced_changes=False,cloud_copy_confirmed=True))
        self.assertEqual(r["status"],"partial")
        self.assertIn("ODVA-METADATA-CONFLICT",codes(r))
        self.assertIn("ODVA-PROXY-CODE",codes(r))

    def test_kfm_policy_and_empty_folders_keep_data(self):
        r=result(onedrive=D(sync_state="error",kfm_state="policy_managed",kfm_issue="other_tenant_suspected",
                            managed=True,unsynced_changes=True,cloud_copy_confirmed=False))
        self.assertTrue({"ODVA-KFM-POLICY","ODVA-KFM-ISSUE","ODVA-LOCAL-CHANGES-HOLD","ODVA-MANAGED"}<=codes(r))
        r=result(onedrive=D(scope="sharepoint_library",kfm_state="on",kfm_issue="empty_folders"))
        self.assertEqual(r["status"],"partial")
        self.assertIn("ODVA-METADATA-CONFLICT",codes(r))

    def test_fod_online_only_need_offline_and_disk_storage(self):
        r=result(onedrive=D(availability="online_only",files_on_demand="enabled",offline_need=True,local_storage="low"))
        self.assertTrue({"ODVA-FOD-CLOUD-ONLY","ODVA-FOD-OFFLINE-NEED","ODVA-LOCAL-STORAGE"}<=codes(r))
        self.assertNotIn("ODVA-FOD-SPACE-REVIEW",codes(r))
        r=result(onedrive=D(availability="always_available",local_storage="low"))
        self.assertIn("ODVA-FOD-SPACE-REVIEW",codes(r))
        self.assertNotIn("ODVA-FOD-CLOUD-ONLY",codes(r))

    def test_fod_disabled_and_online_only_in_windows_conflict(self):
        r=result(onedrive=D(availability="online_only",files_on_demand="disabled"))
        self.assertEqual(r["status"],"partial")
        self.assertIn("ODVA-METADATA-CONFLICT",codes(r))
        self.assertIn("ODVA-FOD-CLOUD-ONLY",codes(r))

    def test_cloud_quota_vs_disk_no_cross_account_inference(self):
        r=result(O(account_kind="outlook_com",issue="send_receive",connection_state="connected",
                   mailbox_quota="ok"),D(account_kind="personal",cloud_quota="full"))
        self.assertIn("ODVA-CLOUD-QUOTA-FULL",codes(r))
        self.assertNotIn("OUTA-CONSUMER-CLOUD-QUOTA",codes(r))
        self.assertNotIn("OUTA-QUOTA-FULL",codes(r))
        r=result(onedrive=D(local_storage="low",cloud_quota="ok"))
        self.assertIn("ODVA-LOCAL-STORAGE",codes(r))
        self.assertNotIn("ODVA-CLOUD-QUOTA-FULL",codes(r))

    def test_cross_mail_sync_interaction_kind_matching_only(self):
        r=result(O(issue="data_file",data_file_type="pst",data_file_location="onedrive_or_sharepoint",
                   pst_backup_state="none"),D(sync_state="processing_changes",blocking_item_type="outlook_pst",
                    unsynced_changes=True,cloud_copy_confirmed=False))
        self.assertTrue({"OUTA-DATA-SYNC-FOLDER","ODVA-DATA-FILE-HOLD","OOD-MAIL-SYNC-INTERACTION"}<=codes(r))
        msg=next(f["message"] for f in r["findings"] if f["code"]=="OOD-MAIL-SYNC-INTERACTION")
        self.assertIn("chưa chứng minh cùng tệp",msg)
        r=result(O(data_file_type="ost",data_file_location="local"),D(sync_state="error",blocking_item_type="outlook_pst"))
        self.assertNotIn("OOD-MAIL-SYNC-INTERACTION",codes(r))

    def test_managed_permission_not_mutated(self):
        r=result(onedrive=D(sync_state="error",scope="sharepoint_library",managed=True,error_category="permission",
                            web_result="fails",cloud_copy_confirmed=True,unsynced_changes=False))
        self.assertTrue({"ODVA-MANAGED","ODVA-PERMISSION-POLICY","ODVA-REMOTE-REVIEW"}<=codes(r))


class RuleReachability(unittest.TestCase):
    """Every catalog rule must be reachable with at least one schema-valid synthetic input.
    Prevent catalog-only phantom implementation and findings absent from catalog.
    """
    def test_all_rules_reachable(self):
        hit=set()
        # Schema and no-match cases.
        for x in ({},{"schema_version":2},{"schema_version":1},{"schema_version":1,"outlook":O()}):
            hit |= codes(analyze(x))
        # Exhaustively cover each field enum independently with a meaningful
        # fixed base; targeted combinations below cover conjunctive rules.
        for sec, factory in (("outlook",O),("onedrive",D)):
            for field, spec in SCHEMA[sec].items():
                vals=(True,False) if spec is bool else spec
                for val in vals:
                    s=factory(**{field:val})
                    r=analyze({"schema_version":1,sec:s})
                    self.assertIn(r["status"],("partial","observed"))
                    hit |= codes(r)
        fixtures=[
            result(O(issue="data_file",data_file_type="pst",data_file_location="network",pst_backup_state="verified",data_file_size_state="large_reported")),
            result(O(issue="data_file",data_file_type="ost",server_copy_confirmed=True,unsynced_changes=False,data_file_location="local")),
            result(O(issue="startup",profile_state="suspected",addin_state="suspected")),
            result(O(variant="new",issue="startup")),
            result(O(variant="new",issue="profile")),
            result(O(variant="new",issue="data_file",data_file_type="pst")),
            result(O(issue="search",cached_mode="cached_exchange",cache_window="limited",indexing_state="pending",search_scope="archive",search_result="old_items_missing")),
            result(O(issue="search",cached_mode="online_exchange",search_scope="all_folders")),
            result(O(variant="new",issue="search",offline_access="enabled",search_result="old_items_missing",network_state="offline")),
            result(O(account_kind="pop",issue="quota",mailbox_quota="prohibit_send")),
            result(O(account_kind="outlook_com",consumer_cloud_quota="warning")),
            result(O(account_kind="outlook_com",consumer_cloud_quota="full")),
            result(O(issue="connection",web_result="works")),
            result(onedrive=D(sync_state="error",web_result="works")),
            result(onedrive=D(availability="always_available",local_storage="low")),
            result(onedrive=D(availability="online_only",offline_need=True)),
            result(O(data_file_type="pst",data_file_location="onedrive_or_sharepoint"),
                   D(sync_state="processing_changes",blocking_item_type="outlook_pst")),
        ]
        for r in fixtures:
            hit|=codes(r)
        self.assertEqual(hit,set(RULES),f"unreachable: {set(RULES)-hit}")
        self.assertEqual(hit,{e["id"] for e in catalog_records()})


if __name__ == "__main__":
    unittest.main()

