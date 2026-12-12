"""Unit tests for DesktopBridge native file dialogs, recent jobs, branding, and preferences."""
from __future__ import annotations

import json
from pathlib import Path

from crate_app.desktop import (
    DesktopBridge,
    add_recent_job,
    load_branding,
    load_preferences,
    save_branding,
    save_preferences,
)


class _MockDialogProvider:
    def __init__(self, open_path: str | None = None, save_path: str | None = None, folder_path: str | None = None):
        self.open_path = open_path
        self.save_path = save_path
        self.folder_path = folder_path

    def open_file(self, directory: str, file_types: tuple[str, ...]) -> str | None:
        return self.open_path

    def save_file(self, directory: str, save_filename: str, file_types: tuple[str, ...]) -> str | None:
        return self.save_path

    def choose_folder(self, directory: str) -> str | None:
        return self.folder_path


def test_desktop_bridge_job_and_export_dialogs(tmp_path: Path):
    job_target = tmp_path / "Jobs" / "pump_42.json"
    prov = _MockDialogProvider(save_path=str(job_target), open_path=str(job_target))
    bridge = DesktopBridge(workspace_dir=tmp_path, dialog_provider=prov)

    payload = {
        "job": {
            "job_no": "P-42",
            "customer": "Acme Pump",
            "product_length_in": 56.125,
            "product_width_in": 31.125,
            "product_height_in": 33.0,
        }
    }
    saved = bridge.save_job_dialog("pump_42", payload)
    assert saved is not None
    assert Path(saved["path"]).is_file()
    assert saved["recent_jobs"][0]["job_no"] == "P-42"

    opened = bridge.open_job_dialog()
    assert opened is not None
    assert opened["job"]["job_no"] == "P-42"
    assert opened["job"]["customer"] == "Acme Pump"

    # Bug 2 regression: save_job_path updates external file in place
    ext_job = tmp_path / "external_share" / "custom.json"
    payload["job"]["customer"] = "Updated Share Pump"
    res_path = bridge.save_job_path(str(ext_job), payload)
    assert Path(res_path["path"]) == ext_job
    assert "Updated Share Pump" in ext_job.read_text(encoding="utf-8")

    # Export STEP, DXF, OBJ(+MTL), XLSX via native Save File dialog
    for fmt, check in [
        ("step", lambda p: "ISO-10303-21;" in p.read_text(encoding="utf-8")),
        ("dxf", lambda p: "SHEET_OUTLINE" in p.read_text(encoding="utf-8")),
        ("obj", lambda p: p.is_file() and p.with_suffix(".mtl").is_file()),
        ("xlsx", lambda p: p.read_bytes().startswith(b"PK\x03\x04")),
    ]:
        out_file = tmp_path / "Exports" / f"out.{fmt}"
        prov.save_path = str(out_file)
        res = bridge.export_file_dialog(fmt, "out", payload)
        assert res is not None and res["fmt"] == fmt
        assert check(Path(res["path"]))


def test_desktop_bridge_templates_branding_and_workspace(tmp_path: Path):
    tpl = tmp_path / "shop_std.drwdot"
    tpl.write_text("template-bytes", encoding="utf-8")

    # Minimal valid 1x1 PNG
    logo = tmp_path / "logo.png"
    logo.write_bytes(
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\nIDATx\x9cc`\x00\x00\x00\x02\x00\x01"
        b"\xe2!\xbc3\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    alt_ws = tmp_path / "shared_shop"

    prov = _MockDialogProvider(open_path=str(tpl), folder_path=str(alt_ws))
    bridge = DesktopBridge(workspace_dir=tmp_path, dialog_provider=prov)

    picked_tpl = bridge.pick_drawing_template(remember=True)
    assert picked_tpl == {"path": str(tpl)}
    assert load_preferences(tmp_path)["drawing_template"] == str(tpl)

    prov.open_path = str(logo)
    picked_logo = bridge.pick_company_logo()
    assert picked_logo is not None
    assert picked_logo["logo_data_url"].startswith("data:image/png;base64,")
    assert load_branding(tmp_path)["logo_data_url"] == picked_logo["logo_data_url"]

    save_branding(tmp_path, {"company_name": "North Woods Crate", "ispm15_enabled": True, "ispm15_stamp": "US-9911 HT"})
    br = load_branding(tmp_path)
    assert br["company_name"] == "North Woods Crate" and br["ispm15_enabled"] is True

    # Recent jobs deduplication & max cap 15
    for i in range(18):
        add_recent_job(tmp_path, tmp_path / f"job_{i}.json", {"job_no": f"J-{i}", "product_length_in": 48, "product_width_in": 40, "product_height_in": 36})
    recents = load_preferences(tmp_path)["recent_jobs"]
    assert len(recents) == 15
    assert recents[0]["job_no"] == "J-17"

    chosen = bridge.choose_workspace_folder()
    assert chosen == {"workspace_dir": str(alt_ws.resolve())}
    assert bridge.workspace_dir == alt_ws.resolve()
    assert json.loads((tmp_path / "app_preferences.json").read_text(encoding="utf-8"))["workspace_dir"] == str(alt_ws.resolve())
