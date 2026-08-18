#!/usr/bin/env python3
import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "export_pptx.py"
SPEC = importlib.util.spec_from_file_location("export_pptx", SCRIPT)
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC and SPEC.loader
SPEC.loader.exec_module(MODULE)


def make_pptx(path: Path, slides: int = 1) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Override PartName="/ppt/presentation.xml" '
            f'ContentType="{MODULE.PPTX_CONTENT_TYPE}"/></Types>',
        )
        archive.writestr("ppt/presentation.xml", '<p:presentation xmlns:p="urn:test"/>')
        for index in range(1, slides + 1):
            archive.writestr(
                f"ppt/slides/slide{index}.xml",
                '<p:sld xmlns:p="urn:test"><p:cSld/></p:sld>',
            )


class FakeProcess:
    def __init__(self):
        self.returncode = None

    def poll(self):
        return self.returncode

    def terminate(self):
        self.returncode = -15

    def kill(self):
        self.returncode = -9

    def wait(self, timeout=None):
        self.returncode = self.returncode if self.returncode is not None else 0
        return self.returncode

    def communicate(self, timeout=None):
        return "", None


class ExportPptxTests(unittest.TestCase):
    def test_parse_agent_browser_version(self):
        self.assertEqual(MODULE.parse_version("agent-browser 0.33.2"), (0, 33, 2))
        self.assertEqual(MODULE.parse_version("v1.4.0-beta.1"), (1, 4, 0))

    @patch.object(MODULE.subprocess, "run")
    @patch.object(MODULE.shutil, "which")
    def test_old_agent_browser_is_upgraded(self, which, run):
        which.side_effect = [
            "/bin/node",
            "/bin/npm",
            "/bin/agent-browser",
            "/bin/npm",
            "/bin/agent-browser",
        ]
        run.side_effect = [
            MODULE.subprocess.CompletedProcess([], 0, "v22.11.0\n"),
            MODULE.subprocess.CompletedProcess([], 0, "agent-browser 0.17.1\n"),
            MODULE.subprocess.CompletedProcess([], 0, "changed 1 package\n"),
            MODULE.subprocess.CompletedProcess([], 0, "agent-browser 0.33.2\n"),
        ]
        self.assertEqual(MODULE.ensure_agent_browser(), "/bin/agent-browser")
        self.assertEqual(run.call_args_list[2].args[0], [
            "/bin/npm", "install", "-g", "agent-browser@latest"
        ])

    @patch.object(MODULE.subprocess, "run")
    @patch.object(MODULE.shutil, "which")
    def test_missing_nodejs_raises_clear_error(self, which, run):
        which.return_value = None
        with self.assertRaisesRegex(MODULE.ExportError, "Node.js is not installed"):
            MODULE.ensure_nodejs()
        run.assert_not_called()

    @patch.object(MODULE.subprocess, "run")
    @patch.object(MODULE.shutil, "which")
    def test_old_nodejs_raises_clear_error(self, which, run):
        which.return_value = "/bin/node"
        run.return_value = MODULE.subprocess.CompletedProcess([], 0, "v16.20.2\n")
        with self.assertRaisesRegex(MODULE.ExportError, "Node.js 18\\+ is required"):
            MODULE.ensure_nodejs()

    @patch.object(MODULE.subprocess, "run")
    @patch.object(MODULE.shutil, "which")
    def test_missing_npm_raises_clear_error(self, which, run):
        which.side_effect = ["/bin/node", None]
        run.return_value = MODULE.subprocess.CompletedProcess([], 0, "v22.11.0\n")
        with self.assertRaisesRegex(MODULE.ExportError, "npm is not installed"):
            MODULE.ensure_nodejs()

    def test_parse_node_version(self):
        self.assertEqual(MODULE.parse_node_version("v22.11.0"), (22, 11, 0))
        self.assertEqual(MODULE.parse_node_version("18.20.4"), (18, 20, 4))

    def test_fade_is_inserted_before_timing(self):
        source = (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<p:sld xmlns:p="urn:test"><p:cSld><p:spTree><p:extLst/>'
            b'</p:spTree></p:cSld><p:clrMapOvr/><p:timing/><p:extLst/></p:sld>'
        )
        result_bytes = MODULE.replace_transition(source, "fade")
        result = result_bytes.decode("utf-8")
        self.assertIn("<p:transition", result)
        self.assertIn("<p:fade/>", result)
        self.assertGreater(result.index("<p:transition"), result.index("<p:clrMapOvr"))
        self.assertLess(result.index("<p:transition"), result.index("<p:timing"))
        MODULE.validate_transition_order(result_bytes, "fade")

    def test_existing_transition_is_replaced_or_removed(self):
        source = (
            b'<p:sld xmlns:p="urn:test"><p:cSld/>'
            b'<p:transition><p:wipe/></p:transition><p:extLst/></p:sld>'
        )
        faded = MODULE.replace_transition(source, "fade").decode("utf-8")
        self.assertNotIn("p:wipe", faded)
        self.assertEqual(faded.count("<p:transition"), 1)
        MODULE.validate_transition_order(faded.encode("utf-8"), "fade")
        cleared = MODULE.replace_transition(source, "none").decode("utf-8")
        self.assertNotIn("p:transition", cleared)
        MODULE.validate_transition_order(cleared.encode("utf-8"), "none")

    def test_nested_transition_is_relocated_to_slide_root(self):
        source = (
            b'<p:sld xmlns:p="urn:test"><p:cSld><p:spTree>'
            b'<p:transition><p:fade/></p:transition><p:extLst/>'
            b'</p:spTree></p:cSld><p:clrMapOvr/><p:extLst/></p:sld>'
        )
        result = MODULE.replace_transition(source, "fade")
        MODULE.validate_transition_order(result, "fade")
        self.assertEqual(MODULE.root_child_names(result), [
            "cSld", "clrMapOvr", "transition", "extLst"
        ])

    def test_patch_transitions_preserves_a_valid_zip(self):
        with tempfile.TemporaryDirectory() as name:
            deck = Path(name) / "test.pptx"
            make_pptx(deck)
            self.assertEqual(MODULE.patch_transitions(deck, "fade"), 1)
            with zipfile.ZipFile(deck) as archive:
                self.assertIsNone(archive.testzip())
                slide = archive.read("ppt/slides/slide1.xml")
                self.assertIn(b"<p:fade/>", slide)

    def test_auth_file_and_environment_are_resolved_without_logging(self):
        with tempfile.TemporaryDirectory() as name:
            auth = Path(name) / "auth.json"
            auth.write_text(
                '{"access_token":"file-access","refreshToken":"file-refresh"}',
                encoding="utf-8",
            )
            with patch.dict(
                MODULE.os.environ,
                {MODULE.ACCESS_TOKEN_ENV: "env-access", MODULE.REFRESH_TOKEN_ENV: "env-refresh"},
                clear=False,
            ):
                self.assertEqual(
                    MODULE.resolve_kimi_auth(auth),
                    ("file-access", "file-refresh"),
                )

    def test_build_payload_includes_auth_only_when_supplied(self):
        manifest = Path(__file__).resolve().parent / "fixtures" / "minimal" / "minimal.pptd"
        anonymous = MODULE.build_payload(manifest)
        authenticated = MODULE.build_payload(manifest, "access", "refresh")
        self.assertNotIn("auth", anonymous)
        self.assertEqual(
            authenticated["auth"],
            {"accessToken": "access", "refreshToken": "refresh"},
        )

    def test_fallback_download_requires_matching_title_and_slide_count(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            baseline = MODULE.download_snapshot([root])
            make_pptx(root / "unrelated.pptx", slides=2)
            make_pptx(root / "关于一例氨气中毒患者的疑难病例讨论｜高柳金.pptx", slides=25)
            result = MODULE.find_new_pptx(
                trusted_roots=[],
                fallback_roots=[root],
                baseline=baseline,
                expected_title="关于一例氨气中毒患者的疑难病例讨论｜高柳金",
                expected_slides=25,
            )
            self.assertEqual(
                result,
                (root / "关于一例氨气中毒患者的疑难病例讨论｜高柳金.pptx").resolve(),
            )

    def test_signature_failure_has_actionable_auth_hint(self):
        state = {"type": "error", "message": MODULE.SIGNATURE_FAILURE_TEXT}
        message = MODULE.export_status_error(state, authenticated=False)
        self.assertIn("KIMI_ACCESS_TOKEN", message)
        self.assertIn("signature validation failed", message)

    def test_host_records_messages_and_passes_auth(self):
        host = MODULE.HOST_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("deckMessageType", host)
        self.assertIn("payload.auth?.accessToken", host)
        self.assertIn("slideConfig.accessToken", host)

    def test_capture_recovers_file_when_download_event_is_missing(self):
        with tempfile.TemporaryDirectory() as name:
            root = Path(name)
            download_dir = root / "downloads"
            download_dir.mkdir()
            recovered = download_dir / "病例讨论.pptx"

            class Browser:
                def start(self, _args):
                    return FakeProcess()

                def evaluate(self, _expression):
                    if not recovered.exists():
                        make_pptx(recovered, slides=3)
                    return '{"status":"message-success","type":"success","message":"导出开始"}'

            with patch.object(MODULE, "system_download_roots", return_value=[]):
                result = MODULE.capture_export_download(
                    Browser(),
                    "e1",
                    root,
                    download_dir,
                    "病例讨论",
                    3,
                    authenticated=True,
                    timeout=3,
                )
            self.assertEqual(result, recovered.resolve())


if __name__ == "__main__":
    unittest.main()
