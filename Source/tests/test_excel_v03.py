"""Excel v0.3 tests: synthetic packages only, no application execution."""
import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile,ZIP_STORED
from package_scan import scan_file
from excel_scan import _lexical,_coord,_cycle_count
BASE=Path(__file__).resolve().parent.parent/"fixtures"/"synthetic.xlsx"
NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT="application/vnd.openxmlformats-officedocument.spreadsheetml."
class ExcelV03(unittest.TestCase):
    def build(self, workbook="",sheet="",parts=(),sheet_parts=()):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup)
        out=Path(tmp.name)/"synthetic-excel-v03.xlsx"
        with ZipFile(BASE) as z:data={n:z.read(n).decode() for n in z.namelist()}
        data["xl/workbook.xml"]=data["xl/workbook.xml"].replace("</workbook>",workbook+"</workbook>")
        if sheet:data["xl/worksheets/sheet1.xml"]=f'<worksheet xmlns="{NS}" xmlns:r="{REL}">{sheet}</worksheet>'
        def append_rel(name,i,kind,target):
            if name not in data:data[name]='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
            data[name]=data[name].replace("</Relationships>",f'<Relationship Id="r{i}" Type="{REL}/{kind}" Target="{target}"/></Relationships>')
        for idx,(kind,path,ct,value) in enumerate(parts+sheet_parts,start=2):
            data["xl/"+path]=value
            data["[Content_Types].xml"]=data["[Content_Types].xml"].replace("</Types>",f'<Override PartName="/xl/{path}" ContentType="{CT+ct}"/></Types>')
            if idx<2+len(parts):append_rel("xl/_rels/workbook.xml.rels",idx,kind,path)
            else:append_rel("xl/worksheets/_rels/sheet1.xml.rels",idx,kind,"../"+path)
        with ZipFile(out,"w",ZIP_STORED) as z:
            for n,b in data.items():z.writestr(n,b)
        return out
    def scan(self,p):
        digest=hashlib.sha256(p.read_bytes()).hexdigest();r=scan_file(p)
        self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(),digest)
        self.assertEqual(r["native_validation"],"NOT_RUN");self.assertFalse(r["auto_repair"])
        self.assertEqual(r["modified_files"],0)
        return r
    def codes(self,r):return {f["code"] for f in r["findings"]}
    def test_volatile_and_quotes(self):
        p=self.build(sheet='<sheetData><row><c r="A1"><f>NOW()+INDIRECT("PRIVATE_TOKEN")</f></c><c r="B1"><f>"RAND()"</f></c><c r="C1"><f>MYRAND()</f></c><c r="D1"><f>Table[RAND()]</f></c><c r="E1"><f>\'NOW()\'!A1</f></c></row></sheetData>')
        r=self.scan(p);self.assertIn("XLS-FORMULA-001",self.codes(r));self.assertEqual(r["metadata"]["volatile_formula_count"],1);self.assertNotIn("PRIVATE_TOKEN",json.dumps(r))
    def test_lexical_heuristic(self):
        for expr in ['"a""NOW()"','Table[Col[NOW()]]',"'A''NOW()'!A1","PRENOW()","Sheet!NOW()","_xlfn.NOW()"]:
            self.assertEqual(_lexical(expr),(0,False))
        self.assertEqual(_lexical('OFFSET(A1,1,2)+NOW()'),(2,False))
        self.assertIsNone(_lexical('"unclosed'))
        self.assertIsNone(_lexical("X"*16385))
        self.assertEqual(_lexical('"#REF!"'),(0,False))
        self.assertEqual(_lexical('#REF!'),(0,True))
    def test_cycle_exact_two_nodes_and_self(self):
        p=self.build(sheet='<sheetData><row><c r="A1"><f>B1</f></c><c r="B1"><f>$A$1</f></c><c r="C1"><f>C1</f></c><c r="D1"><f>SUM(D1)</f></c><c r="E1"><f t="shared" si="0">E1</f></c></row></sheetData>')
        r=self.scan(p);self.assertIn("XLS-CYCLE-001",self.codes(r));self.assertEqual(r["metadata"]["cycle_count"],2);self.assertEqual(r["metadata"]["cycle_cell_count"],3)
    def test_cycle_duplicate_coordinate_skipped(self):
        p=self.build(sheet='<sheetData><row><c r="A1"><f>A1</f></c><c r="A1"><f>A1</f></c></row></sheetData>')
        r=self.scan(p);self.assertNotIn("XLS-CYCLE-001",self.codes(r));self.assertEqual(r["metadata"]["cycle_skipped_sheet_count"],1)
    def test_cycle_nonpure_not_detected(self):
        p=self.build(sheet='<sheetData><row><c r="A1"><f>Other!A1</f></c><c r="B1"><f>B1+C1</f></c><c r="C1"><f t="array" ref="C1">C1</f></c><c r="D1"><f>"D1"</f></c></row></sheetData>')
        r=self.scan(p);self.assertNotIn("XLS-CYCLE-001",self.codes(r))
    def test_coord_bounds(self):
        self.assertEqual(_coord("$XFD$1048576"),(1048576,16384))
        for c in ("A0","XFE1","A1048577","A01","AAAA1","A1:B2"):self.assertIsNone(_coord(c))
        self.assertEqual(_cycle_count({(1,1):(1,2),(1,2):(1,3),(1,3):(1,2)}),(1,2))
    def test_style_invalid_and_count_mismatch(self):
        p=self.build(sheet='<sheetData><row><c r="A1" s="99"><v>1</v></c></row></sheetData>',parts=(("styles","styles.xml","styles+xml",f'<styleSheet xmlns="{NS}"><cellXfs count="2"><xf/></cellXfs></styleSheet>'),))
        r=self.scan(p);self.assertEqual(r["status"],"partial");self.assertIn("XLS-STYLE-001",self.codes(r));self.assertEqual(r["metadata"]["style_cell_reference_invalid_count"],1);self.assertEqual(r["metadata"]["style_declared_count_mismatch"],1)
    def test_style_bloat_advisory(self):
        styles=f'<styleSheet xmlns="{NS}"><cellXfs count="10000">'+("<xf/>"*10000)+'</cellXfs></styleSheet>'
        r=self.scan(self.build(parts=(("styles","styles.xml","styles+xml",styles),)))
        self.assertIn("XLS-STYLE-001",self.codes(r));self.assertEqual(r["metadata"]["cell_xf_count"],10000)
        self.assertEqual(r["status"],"observed")
    def test_fake_style_namespace_not_trusted(self):
        p=self.build(parts=(("styles","styles.xml","styles+xml",'<styleSheet xmlns="urn:fake"><cellXfs count="1"><xf/></cellXfs></styleSheet>'),))
        r=self.scan(p);self.assertIn("XLS-STYLE-001",self.codes(r));self.assertEqual(r["metadata"]["style_parts_invalid_count"],1)
    def test_calc_flags(self):
        r=self.scan(self.build(workbook='<calcPr calcMode="autoNoTable" fullCalcOnLoad="1" iterate="true"/>'))
        self.assertTrue({"XLS-CALC-001","XLS-007"}<=self.codes(r));self.assertEqual(r["metadata"]["calc_mode"],"autoNoTable");self.assertTrue(r["metadata"]["iterative_calculation_flag"])
    def test_calc_untrusted_values_redacted(self):
        r=self.scan(self.build(workbook='<calcPr calcMode="SECRET_MODE" iterate="SECRET_VALUE"/>'))
        self.assertIn("XLS-CALC-001",self.codes(r));self.assertEqual(r["status"],"partial");self.assertNotIn("SECRET_",json.dumps(r))
    def test_names_hidden_broken_redacted(self):
        p=self.build(workbook='<definedNames><definedName name="PRIVATE_NAME" hidden="1">#REF!</definedName><definedName name="hidden">"#REF!"</definedName></definedNames>')
        r=self.scan(p);self.assertIn("XLS-NAME-001",self.codes(r));self.assertEqual(r["metadata"]["defined_name_broken_token_count"],1);self.assertEqual(r["metadata"]["hidden_defined_name_count"],1);self.assertNotIn("PRIVATE_NAME",json.dumps(r))
    def test_sparse_range(self):
        p=self.build(sheet='<dimension ref="A1:XFD1048576"/><sheetData><row><c r="A1"><v>1</v></c><c r="XFD1048576" s="0"/></row></sheetData>')
        r=self.scan(p);self.assertIn("XLS-RANGE-001",self.codes(r));self.assertEqual(r["metadata"]["format_only_cell_count"],1)
    def test_no_false_range_on_compact_data(self):
        p=self.build(sheet='<dimension ref="A1:B1"/><sheetData><row><c r="A1"><v>1</v></c><c r="B1" s="0"/></row></sheetData>')
        r=self.scan(p);self.assertNotIn("XLS-RANGE-001",self.codes(r))
    def test_external_links_indicators_no_payload(self):
        p=self.build(workbook='<externalReferences><externalReference r:id="r2"/></externalReferences>',parts=(("externalLink","externalLinks/link.xml","externallink+xml",f'<externalLink xmlns="{NS}"><externalBook><sheetNames><sheetName val="SECRET_FILE"/></sheetNames></externalBook></externalLink>'),))
        r=self.scan(p);self.assertIn("XLS-LINK-001",self.codes(r));self.assertEqual(r["metadata"]["external_link_parts_count"],1);self.assertNotIn("SECRET_FILE",json.dumps(r))
    def test_connections_pivot_query_redacted(self):
        p=self.build(parts=(("connections","connections.xml","connections+xml",f'<connections xmlns="{NS}"><connection name="PRIVATE_CONNECTION" refreshOnLoad="1"><dbPr connection="PRIVATE_PASSWORD"/></connection></connections>'),("pivotCacheDefinition","pivotCache/pivotCacheDefinition1.xml","pivotcachedefinition+xml",f'<pivotCacheDefinition xmlns="{NS}" refreshOnLoad="true"/>')),sheet_parts=(("queryTable","queryTables/queryTable1.xml","querytable+xml",f'<queryTable xmlns="{NS}" refreshOnLoad="1"/>'),))
        r=self.scan(p);self.assertIn("XLS-CONNECTION-001",self.codes(r));self.assertEqual(r["metadata"]["refresh_on_load_indicator_count"],3);self.assertEqual(r["metadata"]["pivot_cache_count"],1);self.assertNotIn("PRIVATE_",json.dumps(r))
    def test_wrong_mime_connection(self):
        r=self.scan(self.build(parts=(("connections","connections.xml","styles+xml",f'<connections xmlns="{NS}"/>'),)))
        self.assertIn("XLS-CONNECTION-001",self.codes(r));self.assertEqual(r["metadata"]["connection_structure_invalid_count"],1);self.assertEqual(r["status"],"partial")
    def test_malformed_formula_children_no_cycle(self):
        p=self.build(sheet='<sheetData><row><c r="A1"><f>B1<fake:node xmlns:fake="urn:synthetic"/></f></c><c r="B1"><f>A1</f></c></row></sheetData>')
        r=self.scan(p);self.assertNotIn("XLS-CYCLE-001",self.codes(r));self.assertEqual(r["metadata"]["formula_lex_unknown_count"],1)
    def test_bad_cell_or_row_address_no_cycle(self):
        for sheet in ('<sheetData><row><c r="$A$1"><f>A1</f></c></row></sheetData>','<sheetData><row r="2"><c r="A1"><f>A1</f></c></row></sheetData>'):
            r=self.scan(self.build(sheet=sheet));self.assertNotIn("XLS-CYCLE-001",self.codes(r));self.assertEqual(r["metadata"]["cycle_skipped_sheet_count"],1)
if __name__=="__main__":unittest.main()
