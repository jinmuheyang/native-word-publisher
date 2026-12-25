#!/usr/bin/env python3
"""Cross-platform compatibility tests: mocked win32 tool discovery, CJK plot fallbacks, entrypoints, and host-agnostic docs."""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "scripts"
NWP_SH = SCRIPTS_DIR / "nwp"
NWP_CMD = SCRIPTS_DIR / "nwp.cmd"
NWP_CLI = SCRIPTS_DIR / "nwp_cli.py"

sys.path.insert(0, str(SCRIPTS_DIR))
import matplotlib.pyplot as plt  # noqa: E402
import nwp_paths  # noqa: E402
import nwp_plot  # noqa: E402
import word_export  # noqa: E402


def _touch_file(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"stub")
    return path


class TestWindowsDiscovery(unittest.TestCase):
    def _win_env(self, root: Path) -> dict[str, str]:
        return {
            "ProgramFiles": str(root / "Program Files"),
            "ProgramW6432": "",
            "ProgramFiles(x86)": str(root / "Program Files (x86)"),
            "LOCALAPPDATA": str(root / "LocalAppData"),
            "USERPROFILE": str(root / "UserProfile"),
            "SCOOP": "",
            "SCOOP_GLOBAL": "",
            "ProgramData": str(root / "ProgramData"),
            "SystemDrive": str(root / "SysDrive"),
            "WINDIR": str(root / "Windows"),
            "QUARTO_BIN": "",
            "PATH": "",
        }

    def test_find_quarto_windows_locations(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            env = self._win_env(root)
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.object(
                nwp_paths.shutil, "which", return_value=None
            ), mock.patch.dict(os.environ, env, clear=False):
                self.assertIsNone(nwp_paths.find_quarto())

                # Ignore directory with the target filename
                (root / "Program Files/Quarto/bin/quarto.exe").mkdir(parents=True)
                self.assertIsNone(nwp_paths.find_quarto())

                scoop_q = _touch_file(root / "UserProfile/scoop/shims/quarto.exe")
                self.assertEqual(nwp_paths.find_quarto(), str(scoop_q))

                winget_q = _touch_file(root / "LocalAppData/Microsoft/WinGet/Links/quarto.exe")
                self.assertEqual(nwp_paths.find_quarto(), str(winget_q))

                local_q = _touch_file(root / "LocalAppData/Programs/Quarto/bin/quarto.exe")
                self.assertEqual(nwp_paths.find_quarto(), str(local_q))

    def test_find_quarto_program_files_preferred(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            env = self._win_env(root)
            pf_q = _touch_file(root / "Program Files/Quarto/bin/quarto.exe")
            _touch_file(root / "LocalAppData/Programs/Quarto/bin/quarto.exe")
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.object(
                nwp_paths.shutil, "which", return_value=None
            ), mock.patch.dict(os.environ, env, clear=False):
                self.assertEqual(nwp_paths.find_quarto(), str(pf_q))

    def test_find_soffice_windows_locations(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            env = self._win_env(root)
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.object(
                nwp_paths.shutil, "which", return_value=None
            ), mock.patch.dict(os.environ, env, clear=False):
                self.assertIsNone(nwp_paths.find_soffice())

                local_lo = _touch_file(root / "LocalAppData/Programs/LibreOffice/program/soffice.exe")
                self.assertEqual(nwp_paths.find_soffice(), str(local_lo))

                x86_lo = _touch_file(root / "Program Files (x86)/LibreOffice/program/soffice.exe")
                self.assertEqual(nwp_paths.find_soffice(), str(x86_lo))

                pf_lo = _touch_file(root / "Program Files/LibreOffice/program/soffice.exe")
                self.assertEqual(nwp_paths.find_soffice(), str(pf_lo))

        # Scoop custom root_path from ~/.config/scoop/config.json (without SCOOP env var)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            env = self._win_env(root)
            scoop_dir = root / "D_Apps_Scoop"
            cfg = root / "UserProfile/.config/scoop/config.json"
            cfg.parent.mkdir(parents=True, exist_ok=True)
            cfg.write_text(f'{{"root_path": "{scoop_dir.as_posix()}"}}', encoding="utf-8")
            scoop_lo = _touch_file(scoop_dir / "apps/libreoffice/current/LibreOffice/program/soffice.exe")
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.object(
                nwp_paths.shutil, "which", return_value=None
            ), mock.patch.dict(os.environ, env, clear=False):
                self.assertEqual(nwp_paths.find_soffice(), str(scoop_lo))

    def test_find_pandoc_windows_locations(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            env = self._win_env(root)
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.object(
                nwp_paths.shutil, "which", return_value=None
            ), mock.patch.dict(os.environ, env, clear=False):
                with self.assertRaises(RuntimeError):
                    nwp_paths.find_pandoc_cmd()

                quarto_q = _touch_file(root / "Program Files/Quarto/bin/quarto.exe")
                self.assertEqual(nwp_paths.find_pandoc_cmd(), [str(quarto_q), "pandoc"])

                local_p = _touch_file(root / "LocalAppData/Pandoc/pandoc.exe")
                self.assertEqual(nwp_paths.find_pandoc_cmd(), [str(local_p)])

                pf_p = _touch_file(root / "Program Files/Pandoc/pandoc.exe")
                self.assertEqual(nwp_paths.find_pandoc_cmd(), [str(pf_p)])

    def test_find_poppler_tools_windows_locations(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            env = self._win_env(root)
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.object(
                nwp_paths.shutil, "which", return_value=None
            ), mock.patch.dict(os.environ, env, clear=False):
                self.assertIsNone(nwp_paths.find_pdftoppm())
                self.assertIsNone(nwp_paths.find_poppler_tool("pdfinfo"))

                sys_ff = _touch_file(root / "SysDrive/poppler/bin/pdffonts.exe")
                self.assertEqual(nwp_paths.find_poppler_tool("pdffonts"), str(sys_ff))

                pf_ppm = _touch_file(root / "Program Files/poppler-24.08.0/Library/bin/pdftoppm.exe")
                self.assertEqual(nwp_paths.find_pdftoppm(), str(pf_ppm))
                self.assertEqual(nwp_paths.find_poppler_tool("pdftoppm"), str(pf_ppm))

                winget_info = _touch_file(
                    root
                    / "LocalAppData/Microsoft/WinGet/Packages/oschwartz10612.Poppler_8wekyb3d8bbwe"
                    / "poppler-24.08.0/Library/bin/pdfinfo.exe"
                )
                self.assertEqual(nwp_paths.find_poppler_tool("pdfinfo"), str(winget_info))

                scoop_txt = _touch_file(root / "UserProfile/scoop/apps/poppler/current/Library/bin/pdftotext.exe")
                self.assertEqual(nwp_paths.find_poppler_tool("pdftotext"), str(scoop_txt))

                custom_scoop = root / "CustomScoop"
                custom_scoop_ppm = _touch_file(custom_scoop / "shims/pdftoppm.exe")
                with mock.patch.dict(os.environ, {"SCOOP": str(custom_scoop)}, clear=False):
                    self.assertEqual(nwp_paths.find_pdftoppm(), str(custom_scoop_ppm))

    def test_list_theme_paths_ignores_appledouble_files(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            (tdir / "business.json").write_text("{}", encoding="utf-8")
            (tdir / "._business.json").write_bytes(b"\x00\x05\x16\x07\xa3")
            with mock.patch.object(nwp_paths, "THEMES_DIR", tdir):
                paths = nwp_paths.list_theme_paths()
                self.assertEqual([p.name for p in paths], ["business.json"])

    def test_windows_font_dirs_and_word_guards(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            win_fonts = root / "Windows/Fonts"
            win_fonts.mkdir(parents=True)
            env = {
                "LOCALAPPDATA": "",
                "WINDIR": str(root / "Windows"),
            }
            with mock.patch.object(nwp_paths, "IS_MACOS", False), mock.patch.object(
                nwp_paths, "IS_WINDOWS", True
            ), mock.patch.dict(os.environ, env, clear=False):
                dirs = nwp_paths.get_font_dirs()
                self.assertEqual(dirs, [win_fonts])

            with mock.patch.object(nwp_paths, "IS_MACOS", False), mock.patch.object(
                word_export, "IS_MACOS", False
            ):
                self.assertFalse(nwp_paths.has_macos_word())
                self.assertEqual(nwp_paths.resolve_pdf_engine("auto"), "libreoffice")
                with self.assertRaisesRegex(RuntimeError, "libreoffice"):
                    word_export.export_via_word_silent(root / "in.docx", out_pdf=root / "out.pdf")

        with tempfile.TemporaryDirectory() as tmp:
            local_app = Path(tmp) / "LocalAppData"
            with mock.patch.object(nwp_paths, "IS_WINDOWS", True), mock.patch.dict(
                os.environ, {"LOCALAPPDATA": str(local_app)}, clear=False
            ):
                self.assertEqual(
                    nwp_paths.default_fallback_stage_dir(),
                    local_app / "native-word-publisher" / "_word_stage",
                )


class TestPlotFontFallbacks(unittest.TestCase):
    def test_journal_style_includes_windows_cjk_fallbacks(self) -> None:
        self.assertEqual(
            nwp_plot.PREFERRED_FONT_FAMILIES,
            (
                "STIX Two Text",
                "Noto Serif SC",
                "Songti SC",
                "SimSun",
                "Microsoft YaHei",
                "DejaVu Sans",
            ),
        )
        fake_win_fonts = [
            mock.Mock(name="SimSun"),
            mock.Mock(name="Microsoft YaHei"),
            mock.Mock(name="DejaVu Sans"),
        ]
        for entry, fname in zip(fake_win_fonts, ("SimSun", "Microsoft YaHei", "DejaVu Sans")):
            entry.name = fname
        with mock.patch.object(nwp_plot, "register_local_publication_fonts", return_value=0), mock.patch.object(
            nwp_plot.font_manager.fontManager, "ttflist", fake_win_fonts
        ):
            nwp_plot.apply_journal_style(font_size=9.5)
        self.assertEqual(list(plt.rcParams["font.family"]), ["SimSun", "Microsoft YaHei", "DejaVu Sans"])
        self.assertEqual(plt.rcParams["svg.fonttype"], "path")
        self.assertEqual(plt.rcParams["mathtext.fontset"], "stix")
        self.assertEqual(plt.rcParams["font.size"], 9.5)


class TestEntrypointsAndCli(unittest.TestCase):
    def test_nwp_cli_python_subcommand_preserves_args(self) -> None:
        res = subprocess.run(
            [
                sys.executable,
                "-B",
                str(NWP_CLI),
                "python",
                "-c",
                "import sys, nwp_plot; print('OK', sys.argv[1], 'SimSun' in open(nwp_plot.__file__, encoding='utf-8').read())",
                "--flag=val with space",
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        self.assertIn("OK --flag=val with space True", res.stdout)

    def test_bash_entrypoint_syntax_and_no_hardcoded_venv_bin_in_setup(self) -> None:
        if sys.platform != "win32":
            subprocess.run(["bash", "-n", str(NWP_SH)], check=True)
        sh_text = NWP_SH.read_text(encoding="utf-8")
        setup_block = sh_text.split('if [[ "${1:-}" == "setup" ]]; then', 1)[1].split("exit 0\nfi", 1)[0]
        self.assertNotIn(".venv/bin/python", setup_block)
        self.assertIn("_resolve_venv_python", setup_block)
        self.assertIn("Scripts/python.exe", sh_text)
        self.assertIn("MINGW*|MSYS*|CYGWIN*", sh_text)

    @unittest.skipIf(sys.platform == "win32", "Simulates Git Bash via POSIX uname stub")
    def test_bash_entrypoint_sets_windows_mplconfigdir(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fake_bin = Path(tmp) / "bin"
            fake_bin.mkdir()
            win_temp = Path(tmp) / "win_temp"
            win_temp.mkdir()

            uname_stub = fake_bin / "uname"
            uname_stub.write_text("#!/usr/bin/env bash\necho MINGW64_NT-10.0\n", encoding="utf-8")
            uname_stub.chmod(0o755)

            env = dict(os.environ)
            env.pop("MPLCONFIGDIR", None)
            env["TEMP"] = str(win_temp)
            env["PATH"] = f"{fake_bin}:{env.get('PATH', '')}"

            res = subprocess.run(
                [
                    str(NWP_SH),
                    "python",
                    "-c",
                    "import os; print(os.environ['MPLCONFIGDIR']); print(os.environ['PYTHONDONTWRITEBYTECODE'])",
                ],
                env=env,
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=True,
            )
            lines = [line.strip() for line in res.stdout.splitlines() if line.strip()]
            self.assertEqual(lines[0], f"{win_temp}/mpl_cache")
            self.assertEqual(lines[1], "1")

    @unittest.skipUnless(sys.platform == "win32", "Native Windows nwp.cmd execution test")
    def test_windows_cmd_entrypoint_executes(self) -> None:
        env = dict(os.environ)
        env.pop("MPLCONFIGDIR", None)
        res = subprocess.run(
            [
                str(NWP_CMD),
                "python",
                "-c",
                "import os, sys, nwp_plot; print(os.environ['MPLCONFIGDIR']); print(os.environ['PYTHONDONTWRITEBYTECODE']); print(sys.argv[1])",
                "--flag=val with space",
            ],
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        lines = [line.strip() for line in res.stdout.splitlines() if line.strip()]
        self.assertTrue(lines[0].endswith("mpl_cache"), lines)
        self.assertNotIn("/tmp/mpl_cache", lines[0])
        self.assertEqual(lines[1], "1")
        self.assertEqual(lines[2], "--flag=val with space")

    def test_cmd_entrypoint_contract(self) -> None:
        self.assertTrue(NWP_CMD.exists())
        raw = NWP_CMD.read_bytes()
        self.assertIn(b"\r\n", raw)
        text = raw.decode("utf-8")
        self.assertIn("PYTHONDONTWRITEBYTECODE=1", text)
        self.assertIn(r"%TEMP%\mpl_cache", text)
        self.assertNotIn("/tmp/mpl_cache", text)
        self.assertIn(r".venv\Scripts\python.exe", text)
        self.assertIn(r'"%SCRIPT_DIR%\nwp_cli.py" %*', text)
        self.assertIn(":setup", text)
        self.assertIn("--offline", text)
        self.assertIn("--python", text)


class TestHostAgnosticDocsAndOutput(unittest.TestCase):
    def test_no_host_exclusive_instructions(self) -> None:
        targets = [
            REPO_ROOT / "SKILL.md",
            *sorted((REPO_ROOT / "references").glob("*.md")),
            SCRIPTS_DIR / "verify_docx.py",
            SCRIPTS_DIR / "template_analyzer.py",
        ]
        for path in targets:
            text = path.read_text(encoding="utf-8")
            self.assertNotIn("BypassSandbox: true", text, f"Found BypassSandbox: true in {path.name}")
            self.assertIsNone(
                re.search(r"\bvia read_file\b", text),
                f"Found host-specific 'via read_file' in {path.name}",
            )
        skill_text = (REPO_ROOT / "SKILL.md").read_text(encoding="utf-8")
        self.assertIn("scripts/nwp.cmd", skill_text)
        self.assertNotIn("/tmp/nwp_preview", skill_text)
        self.assertNotIn("/tmp/nwp_tpl_preview", skill_text)

        tpl_wf = (REPO_ROOT / "references/template-workflows.md").read_text(encoding="utf-8")
        self.assertNotIn("/tmp/nwp_tpl_preview", tpl_wf)
        self.assertNotIn("/tmp/nwp_pdf_ref", tpl_wf)


if __name__ == "__main__":
    unittest.main()
