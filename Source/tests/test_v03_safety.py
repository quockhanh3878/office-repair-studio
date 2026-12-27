"""Independent v0.3 synthetic-only cross-acceptance tests, no real Office files."""
import hashlib
import json
import os
from pathlib import Path
from unittest.mock import patch
import subprocess
import sys
import tempfile
import unittest
import zipfile
from release_info import VERSION

ROOT=Path(__file__).resolve().parents[1]
ENTRY=ROOT/"office_studio.py"
MARK="PRIVATE_V03_FIXTURE_9ee0"
W="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
P="http://schemas.openxmlformats.org/presentationml/2006/main"
X="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R="http://schemas.openxmlformats.org/officeDocument/2006/relationships"

class V03Safety(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sandbox=Path(tempfile.mkdtemp(prefix="office-v03-qa-"))
    def setUp(self):
        self.case=self.sandbox/self._testMethodName
        self.case.mkdir()
    def file(self,name,data):
        p=self.case/name;p.write_bytes(data);return p
    def package(self,ext,replacements=None,extras=None,name=None):
        source=ROOT/"fixtures"/f"synthetic.{ext}"
        path=self.case/(name or f"fixture.{ext}")
        with zipfile.ZipFile(source) as original,zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
            for item in original.namelist():
                value=original.read(item)
                if replacements and item in replacements:
                    value=replacements[item](value) if callable(replacements[item]) else replacements[item]
                z.writestr(item,value)
            for n,v in (extras or {}).items():z.writestr(n,v)
        return path
    def cli(self,*args):
        p=subprocess.run([sys.executable,"-B",str(ENTRY),*map(str,args)],
            cwd=ROOT,text=True, encoding="utf-8",capture_output=True,timeout=20,
            env={**os.environ,"PYTHONDONTWRITEBYTECODE":"1"})
        self.assertNotIn("Traceback",p.stdout+p.stderr)
        self.assertNotIn(MARK,p.stdout+p.stderr)
        self.assertNotIn(str(self.case),p.stdout+p.stderr)
        return p
    def report(self,p,expected_rc=None):
        if expected_rc is not None:self.assertEqual(p.returncode,expected_rc,(p.stdout[:250],p.stderr))
        r=json.loads(p.stdout)
        self.assertEqual(r["native_validation"],"NOT_RUN")
        self.assertFalse(r["auto_repair"])
        self.assertEqual(r["modified_files"],0)
        return r
    def scan(self,path):
        before=hashlib.sha256(path.read_bytes()).digest()
        p=self.cli("scan","--synthetic","--file",path)
        self.assertEqual(hashlib.sha256(path.read_bytes()).digest(),before)
        return self.report(p)
    def codes(self,r):return {x["code"] for x in r["findings"]}
    def xls(self,cells,*,replacements=None,extras=None,name=None):
        sheet=f'<worksheet xmlns="{X}"><sheetData><row r="1">{cells}</row></sheetData></worksheet>'
        return self.package("xlsx",replacements={"xl/worksheets/sheet1.xml":sheet,**(replacements or {})},extras=extras,name=name)
    def doc(self,body,*,extras=None,replacements=None):
        xml=f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}</w:body></w:document>'
        return self.package("docx",replacements={"word/document.xml":xml,**(replacements or {})},extras=extras)

    def test_excel_cycle_detected_readonly(self):
        p=self.xls('<c r="A1"><f>B1</f><v>1</v></c><c r="B1"><f>A1</f><v>2</v></c>')
        r=self.scan(p)
        self.assertIn("XLS-CYCLE-001",self.codes(r))
        self.assertFalse(r["auto_repair"])

    def test_excel_shared_and_array_excluded_cycle(self):
        p=self.xls('<c r="A1"><f t="shared" si="0" ref="A1:A2">B1</f></c><c r="B1"><f t="array" ref="B1">A1</f></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-CYCLE-001",self.codes(r))

    def test_excel_quoted_function_not_volatile(self):
        p=self.xls(f'<c r="A1"><f>&quot;NOW() {MARK}&quot;</f><v>0</v></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-FORMULA-001",self.codes(r))

    def test_excel_real_volatile_formula_flag(self):
        p=self.xls(f'<c r="A1"><f>IF(&quot;{MARK}&quot;=&quot;x&quot;,NOW(),0)</f><v>0</v></c>')
        r=self.scan(p)
        self.assertIn("XLS-FORMULA-001",self.codes(r))

    def test_excel_fake_formula_namespace_not_counted(self):
        p=self.xls(f'<c r="A1"><fake:f xmlns:fake="urn:synthetic">{MARK}NOW()</fake:f><v>2</v></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-FORMULA-001",self.codes(r))

    def test_excel_cross_sheet_not_claim_same_cycle(self):
        p=self.xls('<c r="A1"><f>Other!B1</f></c><c r="B1"><f>Other!A1</f></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-CYCLE-001",self.codes(r))

    def test_excel_private_formula_and_name_redacted(self):
        p=self.xls(f'<c r="A1"><f>IF(&quot;{MARK}&quot;=&quot;x&quot;,INDIRECT(&quot;B1&quot;),0)</f><v>0</v></c>',
            replacements={"xl/workbook.xml":lambda b:b.replace(b"</workbook>",f'<definedNames><definedName name="{MARK}">#REF!</definedName></definedNames></workbook>'.encode())},
            name=MARK+".xlsx")
        r=self.scan(p)
        self.assertIn("XLS-NAME-001",self.codes(r))
        self.assertNotIn(MARK,json.dumps(r,ensure_ascii=False))

    def test_excel_malformed_sheet_stays_blocked(self):
        p=self.package("xlsx",replacements={"xl/worksheets/sheet1.xml":b"<not-closed>"})
        r=self.scan(p)
        self.assertEqual(r["status"],"blocked")

    def test_excel_zip_traversal_still_blocked(self):
        p=self.package("xlsx",extras={"../escape.xml":"<x/>"})
        r=self.scan(p)
        self.assertEqual(r["status"],"blocked")
        self.assertFalse((self.sandbox/"escape.xml").exists())

    def test_excel_high_ratio_still_blocked(self):
        p=self.package("xlsx",extras={"xl/extra.xml":b"X"*(3*1024*1024)})
        r=self.scan(p)
        self.assertEqual(r["status"],"blocked")

    def test_word_unbalanced_field_detected(self):
        p=self.doc(f'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>{MARK}</w:instrText></w:r></w:p>')
        r=self.scan(p)
        self.assertIn("DOC-006",self.codes(r))

    def test_word_balanced_nested_field_no_false_warning(self):
        p=self.doc('<w:p>'+''.join(f'<w:r><w:fldChar w:fldCharType="{k}"/></w:r>' for k in ("begin","begin","separate","end","separate","end"))+'</w:p>')
        r=self.scan(p)
        self.assertNotIn("DOC-006",self.codes(r))

    def test_word_explicit_invalid_geometry(self):
        p=self.doc('<w:p/><w:sectPr><w:pgSz w:w="100" w:h="100"/><w:pgMar w:left="90" w:right="90" w:top="90" w:bottom="90"/></w:sectPr>')
        r=self.scan(p)
        self.assertIn("DOC-008",self.codes(r))

    def test_word_fake_field_namespace_no_false_warning(self):
        p=self.doc('<w:p><fake:fldChar xmlns:fake="urn:synthetic" fake:fldCharType="begin"/></w:p>')
        r=self.scan(p)
        self.assertNotIn("DOC-006",self.codes(r))

    def test_ppt_invalid_dimensions(self):
        p=self.package("pptx",replacements={"ppt/presentation.xml":lambda v:v.replace(b"</p:presentation>",b'<p:sldSz cx="0" cy="0"/></p:presentation>')})
        r=self.scan(p)
        self.assertIn("PPT-007",self.codes(r))

    def test_ppt_private_shape_not_echoed(self):
        p=self.package("pptx",replacements={"ppt/slides/slide1.xml":
            f'<p:sld xmlns:p="{P}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="3" name="{MARK}"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>'})
        r=self.scan(p)
        self.assertNotIn(MARK,json.dumps(r,ensure_ascii=False))

    def test_advice_requires_synthetic(self):
        path=self.file("m365-windows-snapshot.json",b"{}")
        p=self.cli("advise","--module","m365-windows","--file",path)
        self.assertEqual(p.returncode,2)

    def test_advice_unexpected_module_redacted(self):
        path=self.file("m365-windows-snapshot.json",b"{}")
        p=self.cli("advise","--synthetic","--module",MARK,"--file",path)
        self.assertEqual(p.returncode,2)

    def test_advice_malformed_json_no_trace(self):
        path=self.file("m365-windows-snapshot.json",b'{"bad":')
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",path),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def test_advice_unknown_fields_redacted(self):
        path=self.file(MARK+"-outlook-onedrive-snapshot.json",json.dumps({"schema_version":1,MARK:"fixture"}).encode())
        original=path.read_bytes()
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",path),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])
        self.assertEqual(path.read_bytes(),original)

    def test_advice_duplicate_keys(self):
        p=self.file("m365-windows-snapshot.json",b'{"schema_version":1,"schema_version":1}')
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),2)
        self.assertEqual(r["status"],"blocked")

    def test_advice_symlink_not_followed(self):
        p=self.file("m365-windows-snapshot.json",b'{"schema_version":1}')
        alias=self.case/"alias-snapshot.json";alias.symlink_to(p)
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",alias),2)
        self.assertEqual(r["status"],"blocked")
        self.assertTrue(alias.is_symlink())

    def test_advice_output_no_overwrite(self):
        p=self.file("m365-windows-snapshot.json",b'{"schema_version":1}')
        target=self.file("result.json",b"KEEP")
        out=self.cli("advise","--synthetic","--module","m365-windows","--file",p,"--out",target)
        self.assertEqual(out.returncode,2)
        self.assertEqual(target.read_bytes(),b"KEEP")

    def test_advice_depth_bound(self):
        p=self.file("m365-windows-snapshot.json",b'{"schema_version":1,"x":'+b"["*100+b"0"+b"]"*100+b"}")
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),2)
        self.assertEqual(r["status"],"blocked")

    def test_advice_size_bound(self):
        p=self.file("m365-windows-snapshot.json",b'{}'+b" "*(1024*1024))
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),2)
        self.assertEqual(r["status"],"blocked")

    def test_legacy_word_log_unsupported(self):
        p=self.file("repair-log.xml",b"<log>synthetic fixture</log>")
        r=self.report(self.cli("repair-log","--synthetic","--app","word","--file",p),3)
        self.assertEqual(r["status"],"unsupported")

    def test_legacy_ppt_log_xxe_blocked(self):
        p=self.file("repair-log.xml",f'<!DOCTYPE log [<!ENTITY x SYSTEM "file:///{MARK}">]><log>&x;</log>'.encode())
        result=self.cli("repair-log","--synthetic","--app","powerpoint","--file",p)
        self.assertIn(result.returncode,(2,3))
        r=self.report(result)
        self.assertIn(r["status"],("blocked","unsupported"))

    def test_excel_malformed_formula_children_no_cycle(self):
        p=self.xls('<c r="A1"><f>B1<fake:node xmlns:fake="urn:synthetic"/></f></c><c r="B1"><f>A1</f></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-CYCLE-001",self.codes(r))

    def test_excel_duplicate_coordinates_no_cycle(self):
        p=self.xls('<c r="A1"><f>B1</f></c><c r="A1"><f>B1</f></c><c r="B1"><f>A1</f></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-CYCLE-001",self.codes(r))

    def test_excel_style_relation_type_and_index(self):
        def ct(v):
            return v.replace(b"</Types>",b'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>')
        def rel(v):
            return v.replace(b"</Relationships>",f'<Relationship Id="style" Type="{R}/styles" Target="styles.xml"/></Relationships>'.encode())
        styles=f'<styleSheet xmlns="{X}"><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>'
        p=self.xls('<c r="A1" s="9"><v>5</v></c>',replacements={"[Content_Types].xml":ct,"xl/_rels/workbook.xml.rels":rel},extras={"xl/styles.xml":styles})
        r=self.scan(p)
        self.assertIn("XLS-STYLE-001",self.codes(r))
        self.assertEqual(r["status"],"partial")

    def test_excel_connection_parts_no_string_or_path_echo(self):
        def ct(v):
            return v.replace(b"</Types>",b'<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>')
        def rel(v):
            return v.replace(b"</Relationships>",f'<Relationship Id="conn" Type="{R}/connections" Target="connections.xml"/></Relationships>'.encode())
        con=f'<connections xmlns="{X}"><connection id="1" name="{MARK}" refreshOnLoad="1"><dbPr connection="Server={MARK};Password=fixture"/></connection></connections>'
        p=self.xls('<c r="A1"><v>5</v></c>',replacements={"[Content_Types].xml":ct,"xl/_rels/workbook.xml.rels":rel},extras={"xl/connections.xml":con})
        r=self.scan(p)
        self.assertIn("XLS-CONNECTION-001",self.codes(r))
        self.assertNotIn(MARK,json.dumps(r,ensure_ascii=False))

    def test_excel_large_extent_advisory_only(self):
        sheet=f'<worksheet xmlns="{X}"><dimension ref="A1:A1048576"/><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData></worksheet>'
        p=self.package("xlsx",replacements={"xl/worksheets/sheet1.xml":sheet})
        r=self.scan(p)
        self.assertIn("XLS-RANGE-001",self.codes(r))
        self.assertFalse(r["auto_repair"])

    def test_excel_absolute_stored_coordinate_not_cycle(self):
        p=self.xls('<c r="$A$1"><f>B1</f></c><c r="B1"><f>A1</f></c>')
        r=self.scan(p)
        self.assertNotIn("XLS-CYCLE-001",self.codes(r))

    def test_excel_wrong_row_coordinate_not_cycle(self):
        sheet=f'<worksheet xmlns="{X}"><sheetData><row r="2"><c r="A1"><f>B1</f></c><c r="B1"><f>A1</f></c></row></sheetData></worksheet>'
        p=self.package("xlsx",replacements={"xl/worksheets/sheet1.xml":sheet})
        r=self.scan(p)
        self.assertNotIn("XLS-CYCLE-001",self.codes(r))

    def test_word_revision_ambiguous_no_false_field_count(self):
        p=self.doc('<w:p><w:del><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:del></w:p>')
        r=self.scan(p)
        self.assertNotIn("DOC-006",self.codes(r))

    def test_word_vertical_merge_missing_restart(self):
        p=self.doc('<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>')
        r=self.scan(p)
        self.assertIn("DOC-009",self.codes(r))

    def test_word_style_cycle_private_ids_not_echoed(self):
        styles=f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="{MARK}"><w:basedOn w:val="other"/></w:style><w:style w:type="paragraph" w:styleId="other"><w:basedOn w:val="{MARK}"/></w:style></w:styles>'
        def ct(v):
            return v.replace(b"</Types>",b'<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')
        relxml=f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="{R}/styles" Target="styles.xml"/></Relationships>'
        p=self.doc('<w:p/>',replacements={"[Content_Types].xml":ct},extras={"word/styles.xml":styles,"word/_rels/document.xml.rels":relxml})
        r=self.scan(p)
        self.assertIn("DOC-007",self.codes(r))

    def test_ppt_custom_show_missing_slide_detected(self):
        p=self.package("pptx",replacements={"ppt/presentation.xml":lambda b:b.replace(b"</p:presentation>",f'<p:custShowLst><p:custShow name="{MARK}" id="1"><p:sldLst><p:sld r:id="missing"/></p:sldLst></p:custShow></p:custShowLst></p:presentation>'.encode())})
        r=self.scan(p)
        self.assertIn("PPT-008",self.codes(r))

    def test_advisor_unexpected_output_private_marker_blocked(self):
        # Test the boundary without changing any production module or exposing raw user data.
        sys.path.insert(0,str(ROOT))
        import office_studio
        from m365_windows_advisor import analyze_m365_windows
        source=self.file("m365-windows-snapshot.json",b'{"schema_version":1}')
        evil={"status":"observed","findings":[{"code":"M365A-001","severity":"info",
            "message":"someone@example.invalid","recommendation":"synthetic","evidence":{}}],
            "metadata":{},"limitations":[]}
        with patch("m365_windows_advisor.analyze_m365_windows",return_value=evil):
            result=office_studio._advisor(str(source),"m365-windows")
        self.assertEqual(result["status"],"blocked")
        self.assertNotIn("someone@example.invalid",json.dumps(result))
        self.assertIsNone(result["source"]["sha256"])

    def test_advisor_unexpected_output_depth_blocked(self):
        sys.path.insert(0,str(ROOT))
        import office_studio
        source=self.file("m365-windows-snapshot.json",b'{"schema_version":1}')
        result={"status":"observed","findings":[],"metadata":{"nested":0},"limitations":[]}
        for _ in range(12):result["metadata"]["nested"]={"nested":result["metadata"]["nested"]}
        with patch("m365_windows_advisor.analyze_m365_windows",return_value=result):
            r=office_studio._advisor(str(source),"m365-windows")
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def m365_fixture(self):
        return {"schema_version":1,
            "office":{"installer_type":"click_to_run","product_family":"m365_apps","inventory_state":"complete",
                       "management":"managed","configured_channel":"semi_annual_enterprise",
                       "observed_channel":"monthly_enterprise","build_band":"v2606_or_later","update_state":"failed"},
            "windows":{"family":"windows11","disk_state":"adequate"},
            "symptom":{"app":"excel","primary":"startup_crash","scope":"multiple_files","blank_result":"fails","safe_mode_result":"fails"}}

    def test_m365_valid_advise_not_false_block(self):
        path=self.file("m365-windows-snapshot.json",json.dumps(self.m365_fixture()).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",path),0)
        self.assertIn(r["status"],("observed","partial"))
        self.assertEqual(r["metadata"]["module"],"m365-windows")
        self.assertEqual(r["metadata"]["verification"],"NOT_VERIFIED")
        self.assertTrue({"M365A-CHANNEL-TRANSITION","M365A-UPDATE-STAGE","WINA-WU-OFFICE-DISTINCT","M365A-REPAIR-GATE"}.issubset(self.codes(r)))
        self.assertNotIn("ADV-001",self.codes(r))
        self.assertFalse(any(c.startswith("M365A-REPAIR-C2R-") for c in self.codes(r)))

    def test_m365_advisor_nested_invalid_private_no_hash(self):
        data=self.m365_fixture()
        data["office"]["product_family"]=MARK
        path=self.file("m365-windows-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",path),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])
        self.assertIsNone(r["source"]["size_bytes"])

    def test_m365_unsupported_version(self):
        data=self.m365_fixture()
        data["schema_version"]=99
        path=self.file("m365-windows-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",path),3)
        self.assertEqual(r["status"],"unsupported")
        self.assertIsNone(r["source"]["sha256"])

    def test_m365_valid_batch_routing(self):
        p=self.file("m365-windows-snapshot.json",json.dumps(self.m365_fixture()).encode())
        w=self.package("xlsx")
        r=self.report(self.cli("batch","--synthetic","--file",p,"--file",w),0)
        self.assertEqual([x["input_kind"] for x in r["reports"]],["advisor-m365-windows","package"])
        self.assertIn(r["reports"][0]["status"],("observed","partial"))
        self.assertEqual(r["reports"][0]["metadata"]["module"],"m365-windows")
        self.assertEqual(r["reports"][1]["status"],"observed")

    def outlook_fixture(self):
        return {"schema_version":1,
            "outlook":{"variant":"new","account_kind":"exchange_online","issue":"search",
                "offline_access":"enabled","search_scope":"current_folder","search_result":"old_items_missing","network_state":"offline"},
            "onedrive":{"platform":"windows","account_kind":"work_school","scope":"onedrive","sync_state":"pending",
                "unsynced_changes":True,"cloud_copy_confirmed":False,"availability":"online_only",
                "offline_need":True,"files_on_demand":"enabled"}}

    def test_outlook_new_and_onedrive_safe_positive(self):
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(self.outlook_fixture()).encode())
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",p),0)
        self.assertEqual(r["metadata"]["module"],"outlook-onedrive")
        self.assertEqual(r["metadata"]["verification"],"NOT_VERIFIED")
        self.assertIn("OUTA-NEW-SEARCH",self.codes(r))
        self.assertIn("ODVA-LOCAL-CHANGES-HOLD",self.codes(r))
        self.assertIn("ODVA-FOD-CLOUD-ONLY",self.codes(r))
        self.assertNotIn("OUTA-CLASSIC-SEARCH-INDEX",self.codes(r))
        self.assertNotIn("OUTA-CLASSIC-PROFILE",self.codes(r))

    def test_outlook_classic_pst_unsynced_holds(self):
        data={"schema_version":1,"outlook":{"variant":"classic","account_kind":"pop","issue":"data_file",
              "data_file_type":"pst","data_file_location":"local","pst_backup_state":"unverified",
              "unsynced_changes":True,"server_copy_confirmed":False}}
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",p),0)
        self.assertIn("OUTA-PST-HOLD",self.codes(r))
        self.assertFalse(r["auto_repair"])

    def test_outlook_wrong_type_bool_blocked(self):
        data=self.outlook_fixture();data["onedrive"]["cloud_copy_confirmed"]=1
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",p),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def test_outlook_nested_private_value_blocked(self):
        data=self.outlook_fixture();data["outlook"]["account_kind"]=MARK+"@example.invalid"
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",p),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def test_outlook_batch_explicit_suffix_routing(self):
        a=self.file("selected-outlook-onedrive-snapshot.json",json.dumps(self.outlook_fixture()).encode())
        b=self.file("snapshot.json",b'{"schema_version":1}')
        r=self.report(self.cli("batch","--synthetic","--file",a,"--file",b),0)
        self.assertEqual([x["input_kind"] for x in r["reports"]],["advisor-outlook-onedrive","snapshot"])
        self.assertIn("OUTA-NEW-SEARCH",self.codes(r["reports"][0]))

    def test_cross_advisor_schema_wrong_module_held(self):
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(self.outlook_fixture()).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def test_onedrive_contradictory_up_to_date_unsynced_is_partial(self):
        data=self.outlook_fixture()
        data["onedrive"]["sync_state"]="up_to_date"
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",p),0)
        self.assertEqual(r["status"],"partial")
        self.assertIn("ODVA-METADATA-CONFLICT",self.codes(r))
        self.assertIn("ODVA-LOCAL-CHANGES-HOLD",self.codes(r))

    def test_onedrive_local_vs_cloud_quota_distinct(self):
        data={"schema_version":1,"onedrive":{"platform":"windows","account_kind":"work_school","scope":"onedrive",
                "sync_state":"error","error_category":"local_disk","cloud_quota":"ok","local_storage":"low",
                "unsynced_changes":True,"cloud_copy_confirmed":False}}
        p=self.file("outlook-onedrive-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","outlook-onedrive","--file",p),0)
        self.assertIn("ODVA-LOCAL-STORAGE",self.codes(r))
        self.assertNotIn("ODVA-CLOUD-QUOTA-FULL",self.codes(r))
        self.assertIn("ODVA-LOCAL-CHANGES-HOLD",self.codes(r))

    def test_m365_unstable_disk_repair_gate(self):
        data=self.m365_fixture()
        data["office"].update(management="personal",repair_history="not_attempted")
        data["windows"]["disk_state"]="unstable"
        p=self.file("m365-windows-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),0)
        self.assertIn("WINA-STORAGE-GUARD",self.codes(r))
        self.assertIn("M365A-REPAIR-GATE",self.codes(r))
        self.assertFalse(any(c.startswith("M365A-REPAIR-C2R-") for c in self.codes(r)))

    def test_m365_printer_queue_not_automatic_repair(self):
        data={"schema_version":1,"printing":{"scope":"all_apps","other_app_result":"fails","test_page_result":"fails",
                         "spooler_state":"stopped","queue_state":"stuck","printer_context":"shared"},
                         "symptom":{"app":"excel","primary":"printing"}}
        p=self.file("m365-windows-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),0)
        self.assertIn("WINA-PRINT-QUEUE",self.codes(r))
        self.assertIn("WINA-SPOOLER-REVIEW",self.codes(r))
        self.assertFalse(any(c.startswith("M365A-REPAIR-C2R-") for c in self.codes(r)))

    def test_m365_desktop_signin_not_license_failure(self):
        data={"schema_version":1,"identity":{"sign_in_state":"prompt_loop","browser_sign_in":"works",
                                              "activation_state":"activated","license_assignment":"assigned"}}
        p=self.file("m365-windows-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),0)
        self.assertIn("M365A-SIGNIN-LOCAL",self.codes(r))
        self.assertNotIn("M365A-LICENSE-REVIEW",self.codes(r))

    def test_m365_crash_count_bound(self):
        data={"schema_version":1,"symptom":{"app":"excel","primary":"startup_crash","crash_count":1001}}
        p=self.file("m365-windows-snapshot.json",json.dumps(data).encode())
        r=self.report(self.cli("advise","--synthetic","--module","m365-windows","--file",p),2)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def test_catalog_v03_cross_lane_ids_statuses(self):
        r=self.report(self.cli("catalog"),0)
        indexed={e["id"]:e for e in r["entries"]}
        self.assertEqual(len(indexed),len(r["entries"]))
        expected={"XLS-CYCLE-001","XLS-FORMULA-001","XLS-NAME-001","DOC-006","DOC-009",
                  "PPT-007","PPT-008","RLOG-017","OUTA-NEW-SEARCH","ODVA-LOCAL-CHANGES-HOLD",
                  "M365A-CHANNEL-TRANSITION","M365A-REPAIR-GATE","WINA-PRINT-QUEUE",
                  "PKG-001","XLS-006","ECO-SNAPSHOT-INVALID","RLOG-001","BATCH-001"}
        self.assertTrue(expected.issubset(indexed),sorted(expected-set(indexed)))
        self.assertTrue(all(e["native_validation"]=="NOT_RUN" and e["auto_repair"] is False for e in indexed.values()))
        self.assertGreater(r["metadata"]["total_entries"],122)
        self.assertLess(r["metadata"]["catalog_status_counts"]["implemented"],171)
        self.assertEqual(r["metadata"]["release"],VERSION)

if __name__=="__main__":unittest.main()
