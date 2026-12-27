"""R14 layout/status tests; only bundled fixtures, no user or Office data."""
import copy, pathlib, time, unittest
from office_gui import StudioApp

class GUI14(unittest.TestCase):
    def setUp(self):
        import tkinter as tk
        try:self.root=tk.Tk()
        except tk.TclError:self.skipTest("Tk unavailable")
        self.root.withdraw();self.app=StudioApp(self.root)
        self.addCleanup(self.dispose)
    def dispose(self):
        import gc
        self.app.destroy();self.app=None;self.root=None;gc.collect()
    def pump(self):
        end=time.monotonic()+8
        while self.app.busy() and time.monotonic()<end:self.root.update();time.sleep(.02)
        self.root.update();self.assertFalse(self.app.busy())
    def test_metrics_and_partial_badge(self):
        a=self.app
        next(b for b in a.nav_controls if b.cget("value")=="compare").invoke()
        a.demo_button.invoke();a.start_button.invoke();self.pump()
        self.assertEqual([v.get() for v in a.metric_values],["Giả lập","0","0 tệp"])
        r=copy.deepcopy(a.report);r["status"]="partial";r["metadata"]["comparison"]="different_part_bytes"
        a.show_report(r);self.assertEqual(a.state_text.get(),"CHƯA KIỂM HẾT")
        self.assertIn("CÓ PART KHÁC",a.overview.get("1.0","end"))
        self.assertEqual(str(a.state_badge.cget("style")),"StateAlert.TLabel")
        next(b for b in a.nav_controls if b.cget("value")=="scan").invoke()
        self.assertEqual([v.get() for v in a.metric_values],["—","—","—"])
        self.assertEqual(str(a.export_button.cget("state")),"disabled")
    def test_row_detail_tab(self):
        a=self.app;a.demo_button.invoke();a.start_button.invoke();self.pump()
        ids=a.findings.get_children();self.assertTrue(ids)
        a.findings.selection_set(ids[0]);a.open_finding_detail()
        self.assertEqual(a.notebook.select(),a.detail_tab)
        self.assertIn("Khuyến nghị",a.detail.get("1.0","end"))
if __name__=="__main__":unittest.main()
