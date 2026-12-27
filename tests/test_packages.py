"""Check the contents of the distribution without importing skill code."""
from pathlib import Path
import unittest

root = Path(__file__).resolve().parents[1]
codex = root / "codex/arabic-office-reports"
claude = root / "claude/arabic-office-reports"
muse = root / "muse/arabic_office_reports"


class Packages(unittest.TestCase):
    def test_shared_scripts(self):
        for directory in (codex, claude, muse):
            scripts = directory / "scripts"
            self.assertEqual({p.name for p in scripts.glob("*.py")},
                             {"arabic_report.py", "arabic_xlsx.py"})
            for path in scripts.glob("*.py"):
                self.assertFalse(path.is_symlink())
                self.assertEqual(path.read_text(encoding="utf8"),
                                 (codex / "scripts" / path.name).read_text(encoding="utf8"))

    def test_entrypoints(self):
        self.assertTrue((codex / "agents/openai.yaml").is_file())
        self.assertTrue((muse / "skill.yaml").is_file())
        main = (codex / "SKILL.md").read_text(encoding="utf8")
        self.assertTrue(main.startswith("---\nname: arabic-office-reports\ndescription: "))
        self.assertEqual(main, (claude / "SKILL.md").read_text(encoding="utf8"))
        self.assertEqual(main.split("\n---\n", 1)[1].strip(),
                         (muse / "SKILL.md").read_text(encoding="utf8").strip())

    def test_samples_are_separate(self):
        self.assertEqual({p.name for p in (root / "samples").iterdir()}, {"README.md"})
        for folder in (codex, claude, muse):
            for p in folder.rglob("*"):
                self.assertNotIn(p.suffix.lower(), {".pdf", ".docx", ".xlsx", ".zip"})


if __name__ == "__main__":
    unittest.main()
