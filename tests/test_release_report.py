import argparse
import os
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, os.path.abspath("src"))
import ado_release_report as report  # noqa: E402


class ReleaseReportTests(unittest.TestCase):
    def _make_report(self, count=10, seed=42, top=0, include_raw=False):
        client = report.DummyDataClient(seed=seed, count=count)
        builder = report.ReleaseReportBuilder(client=client, verbose=False, include_raw=include_raw)
        return builder.build_report(top=top)

    def test_dummy_report_shapes_and_kpis(self):
        data = self._make_report(count=10, seed=42)

        self.assertIn("overview", data)
        self.assertIn("summary", data)
        self.assertIn("stages", data)
        self.assertIn("attempts", data)
        self.assertIn("work_items", data)

        self.assertEqual(data["overview"]["total_releases"], 10)
        self.assertEqual(len(data["summary"]), 10)
        self.assertGreaterEqual(len(data["stages"]), 10)

        ov = data["overview"]
        self.assertIn("success_rate_pct", ov)
        self.assertIn("avg_lifecycle_minutes", ov)
        self.assertIn("avg_retries_per_release", ov)
        # v2 new fields
        self.assertIn("sla_breach_count", ov)
        self.assertIn("dora_deploy_frequency_per_day", ov)
        self.assertIn("dora_change_failure_rate_pct", ov)
        self.assertIn("dora_mttr_minutes", ov)

        first = data["summary"][0]
        self.assertIn("health_bucket", first)
        self.assertIn(first["health_bucket"], {"healthy", "attention", "blocked"})
        self.assertIn("release_definition_name", first)
        self.assertIn("ci_pipeline_names", first)
        # v2 fields
        self.assertIn("sla_breach", first)
        self.assertIn("rollback_flag", first)
        self.assertIn("queue_wait_minutes", first)

    def test_dummy_include_raw_switch(self):
        no_raw = self._make_report(count=3, seed=99, top=3, include_raw=False)
        with_raw = self._make_report(count=3, seed=99, top=3, include_raw=True)

        self.assertNotIn("raw_releases", no_raw)
        self.assertIn("raw_releases", with_raw)
        self.assertEqual(len(with_raw["raw_releases"]), 3)

    def test_markdown_summary_writer(self):
        data = self._make_report(count=5, seed=1, top=5)

        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "summary.md")
            report.write_markdown_summary(data, path)
            self.assertTrue(os.path.exists(path))
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            self.assertIn("# Release Executive Summary", content)
            self.assertIn("## Top Failed Stages", content)
            self.assertIn("DORA", content)

    def test_multi_sheet_excel_design_with_master_view(self):
        data = self._make_report(count=4, seed=7, top=4)

        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "report.xlsx")
            report.write_excel(data, path)
            self.assertTrue(os.path.exists(path))

            with zipfile.ZipFile(path, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("xl/workbook.xml", names)
                self.assertIn("xl/worksheets/sheet1.xml", names)
                workbook_xml = zf.read("xl/workbook.xml").decode("utf-8")
                self.assertIn("Dashboard", workbook_xml)
                self.assertIn("Master_View", workbook_xml)
                self.assertIn("Overview_KPIs", workbook_xml)
                self.assertIn("Release_Summary", workbook_xml)

    def test_validate_args_dummy_mode(self):
        args = argparse.Namespace(
            organization=None, project=None, pat=None,
            timeout=60, http_retries=3, definition_id=None, top=100,
            min_created_time=None, max_created_time=None,
            api_version="7.1", output_dir="output", file_prefix="demo",
            include_raw=False, dummy_data=True, dummy_count=10,
            dummy_seed=42, verbose=False, excel_only=False,
        )
        report.validate_args(args)
        # In dummy mode validate_args should not raise

    def test_stage_sla_fields_present(self):
        data = self._make_report(count=5, seed=10)
        for sr in data["stages"]:
            self.assertIn("sla_target_minutes", sr)
            self.assertIn("sla_breach", sr)
            self.assertIn("approval_hold_minutes", sr)

    def test_html_report_writer(self):
        data = self._make_report(count=5, seed=3)
        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "dashboard.html")
            report.write_html_report(data, path)
            self.assertTrue(os.path.exists(path))
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            self.assertIn("DORA", content)
            self.assertIn("Total Releases", content)


if __name__ == "__main__":
    unittest.main()
