# -*- coding: utf-8 -*-
"""
3180 · 运营主管速查卡 的 pytest 用例。

覆盖：数据源结构、硬口径（无金额 / 无敏感串 / 字号下限）、
PDF 结构与文本可提取、PPTX 结构、以及验收脚本 verify.py 的整体通过。
"""
import subprocess
import sys
from pathlib import Path

import yaml
import pytest

BASE = Path(__file__).resolve().parent.parent
SCRIPTS = BASE / "scripts"
CONTENT = BASE / "content" / "card.yaml"
PDF = BASE / "output" / "card.pdf"
PPTX = BASE / "output" / "card.pptx"

sys.path.insert(0, str(SCRIPTS))
import verify  # noqa: E402


@pytest.fixture(scope="module")
def data():
    return verify.load_data()


def test_data_source_is_single_structured_source():
    assert CONTENT.exists()
    assert isinstance(yaml.safe_load(CONTENT.read_text(encoding="utf-8")), dict)


def test_front_has_five_approvals(data):
    apps = data["front"]["approvals"]
    assert len(apps) == 5
    for ap in apps:
        assert len(ap["points"]) >= 2
        assert ap["sla"]
        assert ap["name"]


def test_front_l1_checks_and_ai_boundary(data):
    assert len(data["front"]["l1_checks"]) == 4
    assert len(data["front"]["ai_boundary"]) == 3
    assert data["front"]["rejection_note"]


def test_back_structure(data):
    assert len(data["back"]["risks"]) == 3
    for rk in data["back"]["risks"]:
        assert rk["actions"] and rk["escalation"]
    cert = data["back"]["certification"]
    assert set(cert.keys()) >= {"L1", "L2", "L3"}
    for items in cert.values():
        assert 3 <= len(items) <= 4
    assert len(data["back"]["interventions"]) == 3
    for iv in data["back"]["interventions"]:
        assert iv["trigger"] and iv["owner"]


def test_no_amount_expression(data):
    text = CONTENT.read_text(encoding="utf-8")
    assert "元" not in text
    assert "万元" not in text
    assert "美元" not in text
    assert "USD" not in text


def test_pdf_is_two_pages_and_cjk_extractable(data):
    verify.ensure_artifacts(data)
    doc, pages, sizes, fonts = verify.pdf_extract(PDF)
    assert len(pages) == 2
    assert sizes and min(sizes) >= 9.0
    embedded = any((f[1] == "ttf" or "TrueType" in str(f[2])) for f in fonts)
    assert embedded
    norm = verify.norm(pages[0])
    assert "运营主管速查卡" in norm
    for ap in data["front"]["approvals"]:
        assert verify.norm("时限：" + ap["sla"]) in norm


def test_pptx_two_slides_and_min_font(data):
    verify.ensure_artifacts(data)
    count, sizes, texts = verify.pptx_extract(PPTX)
    assert count == 2
    assert sizes and min(sizes) >= 9.0
    assert any("运营主管速查卡" in t for t in texts)


def test_verify_script_all_pass():
    env = dict(__import__("os").environ)
    env["PYTHONIOENCODING"] = "utf-8"
    proc = subprocess.run(
        [sys.executable, str(SCRIPTS / "verify.py")],
        cwd=str(BASE), capture_output=True, encoding="utf-8", errors="replace",
        env=env,
    )
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert "SUMMARY passed=14 failed=0" in proc.stdout


def test_no_forbidden_sensitive_literals():
    text = ""
    for p in [CONTENT, BASE / "scripts" / "generate_card.py",
              BASE / "scripts" / "verify.py"]:
        text += p.read_text(encoding="utf-8")
    for token in ["cph" + "_", "gho" + "_", "ghp" + "_", "Bear" + "er",
                  "TO" + "DO", "place" + "holder", "local" + "host"]:
        assert token not in text, token
