"""Exercise the public JSON process boundary used by non-Python Agents."""

import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from fixtures import build_docx, profile


class CliTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="tender-cli-")
        self.root = Path(self.temp.name)
        self.source = self.root / "带 空格的标书.docx"
        build_docx(self.source)
        self.config = self.root / "配置.json"
        self.config.write_text(json.dumps(profile(), ensure_ascii=False), encoding="utf-8")

    def tearDown(self):
        self.temp.cleanup()

    def run_cli(self, *args):
        return subprocess.run([sys.executable, "-m", "tender_docx", *map(str, args)],
                              cwd=Path(__file__).resolve().parents[1],
                              text=True, capture_output=True, check=False)

    def test_check_and_modify_public_boundary(self):
        original = self.source.read_bytes()
        checked = self.run_cli("check", "--input", self.source, "--config", self.config)
        self.assertIn(checked.returncode, (0, 1), checked.stdout + checked.stderr)
        report = json.loads(checked.stdout)
        self.assertEqual(report["source"]["sha256"], hashlib.sha256(original).hexdigest())
        result = self.run_cli("modify", "--input", self.source, "--config", self.config,
                              "--expected-sha256", report["source"]["sha256"],
                              "--output-dir", self.root / "new output")
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIsInstance(json.loads(result.stdout), dict)
        self.assertEqual(self.source.read_bytes(), original)
        self.assertEqual((self.root / "new output" / "source.docx").read_bytes(), original)
        self.assertTrue((self.root / "new output" / "revised.docx").is_file())

    def test_report_cannot_overwrite_input_or_existing_file(self):
        before = self.source.read_bytes()
        proc = self.run_cli("check", "--input", self.source, "--config", self.config,
                            "--report", self.source)
        self.assertEqual(proc.returncode, 2)
        self.assertEqual(self.source.read_bytes(), before)
        self.assertIn("error", json.loads(proc.stdout))

    def test_duplicate_json_keys_rejected(self):
        self.config.write_text('{"schema_version":1,"schema_version":2}', encoding="utf-8")
        proc = self.run_cli("check", "--input", self.source, "--config", self.config)
        self.assertEqual(proc.returncode, 2)
        self.assertEqual(json.loads(proc.stdout)["error"]["code"], "INVALID_REQUEST")

    def test_report_file_has_full_inventory(self):
        path = self.root / "check.json"
        proc = self.run_cli("check", "--input", self.source, "--config", self.config, "--report", path)
        self.assertIn(proc.returncode, (0, 1), proc.stdout + proc.stderr)
        result = json.loads(proc.stdout)
        self.assertEqual(result["report"], str(path.resolve()))
        self.assertIn("paragraphs", json.loads(path.read_text())["inventory"])


if __name__ == "__main__":
    unittest.main()
