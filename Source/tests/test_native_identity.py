"""Native-safe synthetic regressions for Windows file identity guard.

Only copied/generated small fixtures, no Office/COM or user data.
"""
from contextlib import contextmanager
from pathlib import Path
import hashlib, json, os, shutil, stat, subprocess, sys, tempfile, unittest
from unittest.mock import patch
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
import common
import office_studio

def sha(p): return hashlib.sha256(p.read_bytes()).hexdigest()
def ids(result): return {x["code"] for x in result["findings"]}

class NativeIdentityTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(prefix="office-native-id-")
        self.addCleanup(self.temp.cleanup)
        self.case=Path(self.temp.name).resolve()

    def fixture(self,name):
        p=self.case/Path(name).name
        shutil.copyfile(ROOT/"fixtures"/name,p)
        # Explicit different mtime from creation; reproduces previous P0.
        os.utime(p,ns=(1700000000000000000,1700000000000000000))
        return p

    def data(self,name,b):
        p=self.case/name;p.write_bytes(b);return p

    def cli(self,*args):
        env={**os.environ,"PYTHONUTF8":"0","PYTHONIOENCODING":"cp1252","PYTHONDONTWRITEBYTECODE":"1"}
        cp=subprocess.run([sys.executable,"-B",str(ROOT/"office_studio.py"),*map(str,args)],
            cwd=ROOT,env=env,capture_output=True,timeout=30)
        self.assertNotIn(b"Traceback",cp.stdout+cp.stderr)
        return cp

    def test_copied_fixture_cli_utf8_all_routes(self):
        scenarios=[
          ("synthetic.xlsx",["scan","--synthetic"],"observed"),
          ("synthetic.docx",["scan","--synthetic"],"observed"),
          ("synthetic.pptx",["scan","--synthetic"],"partial"),
          ("office-snapshot.json",["snapshot","--synthetic"],"partial"),
          ("v03/outlook-onedrive-snapshot.json",["advise","--synthetic","--module","outlook-onedrive"],"observed"),
          ("v03/m365-windows-snapshot.json",["advise","--synthetic","--module","m365-windows"],"partial"),
        ]
        for name,args,expected in scenarios:
            with self.subTest(name=name):
                p=self.fixture(name);before=sha(p)
                cp=self.cli(*args,"--file",p)
                self.assertEqual(cp.returncode,0,cp.stderr.decode("utf-8"))
                r=json.loads(cp.stdout.decode("utf-8"))
                self.assertEqual(r["status"],expected)
                self.assertEqual(r["native_validation"],"NOT_RUN")
                self.assertFalse(r["auto_repair"]);self.assertEqual(r["modified_files"],0)
                self.assertEqual(sha(p),before)
                self.assertEqual(r["source"]["sha256"],before)
        cp=self.cli("catalog")
        self.assertEqual(cp.returncode,0)
        self.assertIn("entries",json.loads(cp.stdout.decode("utf-8")))

    def test_stable_after_valid_change_before_open(self):
        p=self.data("fixture.bin",b"start");p.write_bytes(b"later")
        os.utime(p,ns=(1700000000000000000,1700000000000000000))
        with common.open_input(p,1024) as (f,before,q):
            self.assertEqual(f.read(),b"later")
            digest,n=common.file_hash(f,1024)
            self.assertEqual(n,5)
            self.assertEqual(digest,sha(p))
            common.check_unchanged(f,before,q,digest,1024)

    def test_same_size_replacement_between_snapshot_and_open(self):
        p=self.data("input.bin",b"aaa")
        replacement=self.data("replacement.bin",b"bbb")
        original=common.open_read
        def swap(path,flags):
            os.replace(replacement,p)
            return original(path,flags)
        with patch.object(common,"open_read",side_effect=swap):
            with self.assertRaises(common.ScanBlocked):
                with common.open_input(p,1024):
                    self.fail("changed path opened")
        self.assertEqual(p.read_bytes(),b"bbb")

    def test_live_read_pin_blocks_write_and_rename(self):
        p=self.data("p.bin",b"abc")
        q=self.data("q.bin",b"xyz")
        if os.name=="nt":
            with common.open_input(p,1024) as (f,before,path):
                with self.assertRaises(OSError): p.write_bytes(b"zzz")
                with self.assertRaises(OSError): os.replace(q,p)
                digest,n=common.file_hash(f,1024)
                common.check_unchanged(f,before,path,digest,1024)
                self.assertEqual(n,3)
            self.assertEqual(p.read_bytes(),b"abc");self.assertEqual(q.read_bytes(),b"xyz")
        else:
            with self.assertRaises(common.ScanBlocked):
                with common.open_input(p,1024):
                    p.write_bytes(b"zzz")

    def test_hardlink_refused(self):
        p=self.data("input.bin",b"abc");q=self.case/"other.bin"
        try: os.link(p,q)
        except (OSError,NotImplementedError):self.skipTest("hardlink fixture unavailable")
        with self.assertRaises(common.ScanBlocked):
            with common.open_input(p,1024):self.fail("hardlink read")
        self.assertEqual(p.read_bytes(),b"abc")

    @unittest.skipUnless(os.name=="nt","Windows lexical rejection")
    def test_dos_ads_unc_paths_blocked_before_metadata(self):
        for raw in (str(self.case/"conin$.txt"),str(self.case/"COM\u00b9.txt"),
                    str(self.case/"file.json:other"),r"\\not-a-real-host\synthetic\file"):
            with self.subTest(raw=raw):
                with self.assertRaises(common.ScanBlocked):common.validate_path(raw)

    def test_batch_pin_nested_scanner_and_duplicate(self):
        p=self.fixture("synthetic.xlsx");q=self.fixture("synthetic.docx")
        before={p:sha(p),q:sha(q)}
        r=office_studio.batch_report(files=[p,p,q])
        self.assertEqual([x["status"] for x in r["reports"]],["observed","blocked","observed"])
        self.assertIn("BATCH-004",ids(r["reports"][1]))
        self.assertEqual(before,{a:sha(a) for a in before})

    @unittest.skipUnless(os.name=="nt","Windows deny-write share policy")
    def test_batch_holds_pin_until_adapter_finishes(self):
        p=self.fixture("synthetic.xlsx")
        original=office_studio.scan_file
        def guarded(path,limits):
            with self.assertRaises(OSError):Path(path).write_bytes(b"replacement")
            return original(path,limits)
        before=sha(p)
        with patch.object(office_studio,"scan_file",side_effect=guarded):
            r=office_studio.batch_report(files=[p])
        self.assertEqual(r["reports"][0]["status"],"observed");self.assertEqual(sha(p),before)

    def test_atomic_output_verify_and_no_overwrite(self):
        p=self.case/"report.json"
        obj={"kind":"synthetic","message":"\u0111\u00e3 ki\u1ec3m tra"}
        common.write_report(obj,p)
        b=p.read_bytes();self.assertEqual(json.loads(b),obj)
        self.assertEqual(p.stat().st_nlink,1)
        self.assertEqual(list(self.case.iterdir()),[p])
        with self.assertRaises(common.ScanBlocked):common.write_report({"other":1},p)
        self.assertEqual(p.read_bytes(),b)

    def test_atomic_competing_destination_preserved(self):
        p=self.case/"report.json";real_link=os.link
        def collide(*args,**kwargs):
            p.write_bytes(b"COMPETING SYNTHETIC OWNER")
            return real_link(*args,**kwargs)
        with patch.object(common.os,"link",side_effect=collide):
            with self.assertRaises(common.ScanBlocked):common.write_report({"fixture":1},p)
        self.assertEqual(p.read_bytes(),b"COMPETING SYNTHETIC OWNER")
        self.assertEqual(list(self.case.iterdir()),[p])

    def test_native_read_only_xml_recovery_route(self):
        p=self.data("synthetic-recovery-log.xml",b'<recoveryLog xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><removedRecords><removedRecord>Removed Records: Formula from /xl/worksheets/sheet1.xml part</removedRecord></removedRecords></recoveryLog>')
        before=sha(p);cp=self.cli("repair-log","--synthetic","--file",p)
        self.assertIn(cp.returncode,(0,1))
        self.assertIn(json.loads(cp.stdout.decode("utf-8"))["status"],("observed","partial"))
        self.assertEqual(sha(p),before)

if __name__=="__main__":unittest.main(verbosity=2)
