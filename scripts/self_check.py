#!/usr/bin/env python3
"""
scripts/self_check.py - P Studio 全自动语法、办公文件解析(.docx/.xlsx)与无头浏览器端到端自检脚本

验收项：
1. JSON 配置文件 (version.json, apps/manifest.json, wrangler.jsonc, site.webmanifest, view.webmanifest) 与图标资源完整性；
2. 全部 JS / MJS 文件通过 `node --check` 语法检查；
3. 无头 Chromium 分别在桌面端 (1280x840) 与手机端 (390x844) 访问工作台、纯净工具页 (/view) 及所有预置办公应用（浅色 + 深色主题切换）：
   - 0 console.error
   - 0 pageerror (未捕获异常)
   - 0 意外 HTTP >= 400 请求
   - 0 水平滚动溢出
4. 三大办公应用真实二进制文件与 AI 提炼验收：
   - 动态生成真实 OOXML `.docx`（含标题、段落与表格）导入 `doc-copilot`，验证原生 ZIP+XML 解析与 AI 提炼；
   - 动态生成真实 OOXML `.xlsx`（多工作表 + 共享字符串 + 数值）导入 `data-insight`，验证多 Sheet 透视计算、Canvas 绘图与 AI 数据洞察；
   - 在 `report-writer` 中导入文档素材并一键生成周报、编辑与本地归档；
5. 协作舱多模态 + 办公文件上传落盘与回信闭环：
   - 动态口令拦截 (`P2026`) 与验证解锁；
   - 同时上传 `.xlsx` + `.docx` + `.png` + `.mp4`、大文件分片上传与 HTTP 206 Range 流式读取；
   - 「提交执行」后 `mailbox_cli.mjs pull --pending --download` 完整下载原文件至 `.mailbox-cache/` 并校验字节一致，以及 `reply` 交付卡片渲染。
"""
import io
import json
import os
import pathlib
import shutil
import socket
import subprocess
import tempfile
import time
import urllib.request
import zipfile

from PIL import Image
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parent.parent


def find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def check_json_and_files():
    required_files = [
        "index.html",
        "result.html",
        "studio.html",
        "view.html",
        "worker.js",
        "wrangler.jsonc",
        "version.json",
        "apps/manifest.json",
        "manifest.webmanifest",
        "site.webmanifest",
        "view.webmanifest",
        "GEMINI.md",
        "src/bazi-engine.mjs",
        "src/bazi-ai.mjs",
        "assets/bazi-config.js",
        "assets/bazi-deep.js",
        "assets/bazi-deep.css",
        "assets/bazi-mark.svg",
        "assets/bazi-icon-256.png",
        "assets/deep-generated-art.webp",
        "assets/china-regions.js",
        "assets/shensha-info.js",
        "assets/preview-engine.js",
        "assets/preview-rules-v3.json",
        "shared/studio.css",
        "shared/studio.js",
        "shared/collaborator.js",
        "shared/office-parser.js",
        "shared/office-ai.js",
        "shared/office-pptx.js",
        "shared/office-theme.css",
        "scripts/mailbox_cli.mjs",
        "scripts/dev_server.mjs",
        "scripts/snapshot_version.py",
        "scripts/rollback.py",
        "favicon-16x16.png",
        "favicon-32x32.png",
        "apple-touch-icon.png",
        "icon-192.png",
        "icon-512.png",
    ]
    for rel in required_files:
        p = ROOT / rel
        assert p.is_file() and p.stat().st_size > 0, f"缺少必要文件或文件为空: {rel}"

    for clean_rel in ["index.html", "result.html", "assets/bazi-deep.js", "assets/preview-rules-v3.json"]:
        content_low = (ROOT / clean_rel).read_text(encoding="utf-8").lower()
        for forbidden in ("zhenyi", "真一", "googleapis", "lock-gold"):
            assert forbidden not in content_low, f"{clean_rel} 仍残留外部品牌或禁止引用: {forbidden}"

    vdata = json.loads((ROOT / "version.json").read_text(encoding="utf-8"))
    assert "version" in vdata and "build" in vdata, "version.json 缺少 version 或 build 字段"

    manifest = json.loads((ROOT / "apps" / "manifest.json").read_text(encoding="utf-8"))
    assert isinstance(manifest.get("apps"), list) and len(manifest["apps"]) >= 3, "apps/manifest.json 应包含至少 3 个预置办公应用"

    for app in manifest["apps"]:
        app_id = app.get("id")
        assert app_id, "apps/manifest.json 存在缺少 id 的项目条目"
        entry = app.get("entry") or f"/apps/{app_id}/index.html"
        entry_rel = entry.lstrip("/")
        if entry_rel.endswith("/"):
            entry_rel += "index.html"
        assert (ROOT / entry_rel).is_file(), f"子项目入口文件不存在: {entry_rel}"

    wrangler = json.loads((ROOT / "wrangler.jsonc").read_text(encoding="utf-8"))
    assert wrangler.get("name") in ("p", "p-studio"), "wrangler.jsonc name 应为 p 或 p-studio"
    print("✅ [1/6] JSON 结构、静态文件完整性与无外部品牌残留检查通过")
    return manifest["apps"]


def check_js_syntax():
    js_files = [
        "worker.js",
        "src/bazi-engine.mjs",
        "src/bazi-ai.mjs",
        "assets/bazi-config.js",
        "assets/bazi-deep.js",
        "assets/china-regions.js",
        "assets/shensha-info.js",
        "assets/preview-engine.js",
        "assets/ios-install-hint.js",
        "shared/studio.js",
        "shared/collaborator.js",
        "shared/office-parser.js",
        "shared/office-ai.js",
        "shared/office-pptx.js",
        "scripts/mailbox_cli.mjs",
        "scripts/dev_server.mjs",
    ]
    for app_js in (ROOT / "apps").rglob("*.js"):
        js_files.append(str(app_js.relative_to(ROOT)))

    for rel in js_files:
        res = subprocess.run(["node", "--check", str(ROOT / rel)], capture_output=True, text=True)
        if res.returncode != 0:
            raise AssertionError(f"JS 语法错误 ({rel}):\n{res.stderr}")
    print(f"✅ [2/6] JS/ESM 语法校验通过 ({len(js_files)} 个文件)")


def check_bazi_engine_accuracy():
    script = """
import { handleBaziPaipan, handleBaziLiuyue, handleBaziJudgment, computeBaziSynastry, generateBaziAiReport } from './src/bazi-ai.mjs';

const solar = handleBaziPaipan({
  name: '排盘校验',
  gender: 'male',
  birthday: '1992-08-18',
  birth_time: '14:35',
  longitude: 116.4074,
  timezone_id: 'Asia/Shanghai',
  use_true_solar_time: true
});
if (solar.status !== 200 || !solar.body.ok) throw new Error('公历真太阳时排盘失败');
const d = solar.body.data;
const pillars = [d.bazi.year_pillar, d.bazi.month_pillar, d.bazi.day_pillar, d.bazi.hour_pillar]
  .map(p => p.heavenly_stem + p.earthly_branch).join(' ');
if (pillars !== '壬申 戊申 丙寅 乙未') throw new Error('四柱计算偏差: ' + pillars);
if (!d.blind_judgment?.ok || !d.blind_judgment?.presentation?.title) throw new Error('盲派第一主功未生成');

const direct = handleBaziPaipan({
  name: '直排测试',
  gender: 'female',
  input_mode: 'pillars',
  direct_pillars: { year: '甲子', month: '丙寅', day: '丁卯', hour: '庚戌' },
  direct_birth_year: '1984',
  direct_qiyun_year: '3'
});
if (direct.status !== 200 || !direct.body.ok) throw new Error('四柱直排失败');

const ly = handleBaziLiuyue({ year: 2026, day_stem: d.day_master.stem });
if (ly.status !== 200 || ly.body.data.months.length !== 12) throw new Error('十二节令流月生成异常');

const jg = handleBaziJudgment({ chart: d, now: '2026-06-15T12:00:00.000Z' });
if (jg.status !== 200 || !jg.body.ok) throw new Error('岁运时点重算异常');

const syn = computeBaziSynastry(d, { name: '甲方', gender: 'male' }, direct.body.data, { name: '乙方', gender: 'female' });
if (!(syn.score >= 60 && syn.score <= 98) || syn.pillarComparisons.length !== 4) throw new Error('双人合盘计算异常');

const rep = await generateBaziAiReport({ topic: 'guide', chart: d, profile: { name: '排盘校验', gender: 'male' } });
if (!rep.ok || rep.text.length < 200) throw new Error('命书报告生成异常');
"""
    res = subprocess.run(["node", "--input-type=module", "-e", script], cwd=str(ROOT), capture_output=True, text=True)
    if res.returncode != 0:
        raise AssertionError(f"盲派排盘与岁运判盘引擎校验失败:\n{res.stderr}\n{res.stdout}")
    print("✅ [3/6] 盲派四柱排盘、真太阳时、十二节令流月、做功判盘与双人合盘引擎回归通过")


def make_minimal_mp4_bytes() -> bytes:
    ftyp = b"\x00\x00\x00\x18ftypmp42\x00\x00\x00\x00mp42isom"
    mdat_payload = b"\x11\x22\x33\x44" * 2048
    mdat_size = (8 + len(mdat_payload)).to_bytes(4, "big")
    return ftyp + mdat_size + b"mdat" + mdat_payload


def make_real_docx_bytes() -> bytes:
    buf = io.BytesIO()
    doc_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>2026年度运营复盘专报</w:t></w:r></w:p>
    <w:p><w:r><w:t>全年累计完成企业客户交付 128 家，综合回款达成率 96.4%，客户净推荐值提升显著。</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>重点事项</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>负责人</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Q1渠道激励方案落地</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>王总监</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"""
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>')
        zf.writestr("word/document.xml", doc_xml)
    return buf.getvalue()


def make_real_xlsx_bytes() -> bytes:
    buf = io.BytesIO()
    workbook_xml = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="经营汇总" sheetId="1" r:id="rId1"/>
    <sheet name="分部明细" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"""
    rels_xml = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"""
    sst_xml = """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="5">
  <si><t>大区</t></si>
  <si><t>营收额</t></si>
  <si><t>华东区</t></si>
  <si><t>华南区</t></si>
  <si><t>华北区</t></si>
</sst>"""
    sheet1_xml = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>850000</v></c></row>
    <row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3"><v>620000</v></c></row>
    <row r="4"><c r="A4" t="s"><v>4</v></c><c r="B4"><v>530000</v></c></row>
  </sheetData>
</worksheet>"""
    sheet2_xml = sheet1_xml.replace("850000", "410000")
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/sharedStrings.xml", sst_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)
    return buf.getvalue()


def test_multipart_and_range_api(base_url: str, access_code: str):
    headers_json = {"Content-Type": "application/json", "X-Access-Code": access_code}
    raw_video = make_minimal_mp4_bytes() * 4

    req_init = urllib.request.Request(
        f"{base_url}/api/mailbox/media/multipart?action=create",
        data=json.dumps({
            "fileName": "multipart_office_demo.mp4",
            "mime": "video/mp4",
            "size": len(raw_video),
            "preferredChunkSize": 16384
        }).encode("utf-8"),
        headers=headers_json,
        method="POST"
    )
    with urllib.request.urlopen(req_init, timeout=5) as resp:
        init_data = json.loads(resp.read().decode("utf-8"))
    assert init_data.get("ok"), f"分片上传初始化失败: {init_data}"

    key = init_data["key"]
    upload_id = init_data["uploadId"]
    media_id = init_data["mediaId"]
    half = len(raw_video) // 2
    parts = []

    for idx, chunk in enumerate([raw_video[:half], raw_video[half:]], start=1):
        req_part = urllib.request.Request(
            f"{base_url}/api/mailbox/media/multipart?action=upload-part&key={key}&uploadId={upload_id}&partNumber={idx}",
            data=chunk,
            headers={"Content-Type": "application/octet-stream", "X-Access-Code": access_code},
            method="PUT"
        )
        with urllib.request.urlopen(req_part, timeout=5) as resp:
            pdata = json.loads(resp.read().decode("utf-8"))
        assert pdata.get("ok"), f"分片 {idx} 上传失败: {pdata}"
        parts.append(pdata["part"])

    req_comp = urllib.request.Request(
        f"{base_url}/api/mailbox/media/multipart?action=complete",
        data=json.dumps({
            "mediaId": media_id,
            "key": key,
            "uploadId": upload_id,
            "parts": parts,
            "fileName": "multipart_office_demo.mp4",
            "mime": "video/mp4",
            "size": len(raw_video)
        }).encode("utf-8"),
        headers=headers_json,
        method="POST"
    )
    with urllib.request.urlopen(req_comp, timeout=5) as resp:
        comp_data = json.loads(resp.read().decode("utf-8"))
    assert comp_data.get("ok") and comp_data["media"]["size"] == len(raw_video), "分片合并大小不一致"

    media_url = f"{base_url}{comp_data['media']['url']}"
    req_range = urllib.request.Request(media_url, headers={"Range": "bytes=0-15"}, method="GET")
    with urllib.request.urlopen(req_range, timeout=5) as resp:
        assert resp.status == 206, f"期望 HTTP 206 Partial Content，实际为 {resp.status}"
        body_slice = resp.read()
        assert body_slice == raw_video[:16], "Range 返回字节与原文件切片不一致"


def run_e2e_browser_checks(registered_apps):
    port = find_free_port()
    base_url = f"http://127.0.0.1:{port}"
    env = os.environ.copy()
    env["PORT"] = str(port)
    env["HOST"] = "127.0.0.1"

    proc = subprocess.Popen(
        ["node", str(ROOT / "scripts" / "dev_server.mjs")],
        cwd=str(ROOT),
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )

    created_cache_dirs = []
    pre_existing_cache = set()
    cache_root = ROOT / ".mailbox-cache"
    if cache_root.is_dir():
        pre_existing_cache = {p.name for p in cache_root.iterdir()}

    try:
        ready = False
        for _ in range(40):
            try:
                with urllib.request.urlopen(f"{base_url}/api/health", timeout=1) as r:
                    if r.status == 200:
                        ready = True
                        break
            except Exception:
                time.sleep(0.1)
        assert ready, "本地测试服务器启动超时"

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = pathlib.Path(tmpdir)

            docx_path = tmp_path / "annual_review.docx"
            docx_bytes = make_real_docx_bytes()
            docx_path.write_bytes(docx_bytes)

            xlsx_path = tmp_path / "regional_revenue.xlsx"
            xlsx_bytes = make_real_xlsx_bytes()
            xlsx_path.write_bytes(xlsx_bytes)

            img_path = tmp_path / "table_screenshot.png"
            img = Image.new("RGB", (320, 200), (37, 99, 235))
            img.save(img_path, "PNG")
            img_bytes = img_path.read_bytes()

            vid_path = tmp_path / "workflow_demo.mp4"
            vid_bytes = make_minimal_mp4_bytes()
            vid_path.write_bytes(vid_bytes)

            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)

                # 1. Desktop (1280x840) & Mobile (390x844) responsive zero-error checks across Bazi Home (/), Result (/result.html), Studio (/studio), /view & all apps
                for vp_name, width, height in [("desktop", 1280, 840), ("mobile", 390, 844)]:
                    context = browser.new_context(viewport={"width": width, "height": height})
                    page = context.new_page()
                    console_errors = []
                    page_errors = []
                    bad_responses = []

                    page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
                    page.on("pageerror", lambda err: page_errors.append(str(err)))
                    page.on("response", lambda r: bad_responses.append(f"{r.status} {r.url}") if r.status >= 400 else None)

                    # 1a. Bazi Main Site (/) -> Select birth place -> True Solar Time preview -> Run Paipan -> /result.html all 5 tabs!
                    page.goto(base_url, wait_until="networkidle")
                    overflow = page.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
                    assert overflow <= 1, f"{vp_name} 八字排盘首页出现水平滚动溢出: {overflow}px"

                    page.fill("#name", "测试命主")
                    page.click("#placeBtn")
                    page.wait_for_selector("#placeMask.show")
                    page.fill("#placeSearch", "余杭区")
                    page.wait_for_selector("#placeList .search-result")
                    page.locator("#placeList .search-result").first.click()
                    page.click("#placeConfirm")
                    page.wait_for_function("() => !document.querySelector('#placeText').classList.contains('placeholder')")
                    page.click("#submit")
                    page.wait_for_url("**/result.html**", timeout=8000)
                    page.wait_for_selector("#page:not([hidden])")

                    # Check all 5 tabs in result.html: info, basic, professional, judgment, deep
                    tab_selector_prefix = ".pc-nav button[data-mode=" if width >= 900 else ".tabbar button[data-mode="
                    for mode in ["info", "basic", "professional", "judgment", "deep"]:
                        page.click(f'{tab_selector_prefix}"{mode}"]')
                        page.wait_for_selector(f"#{mode}View.active")
                        if mode == "professional":
                            page.wait_for_function("() => document.querySelectorAll('#liuyue button').length === 12", timeout=5000)
                        if mode == "deep":
                            page.wait_for_function("() => (document.querySelector('#baziReportBody')?.innerText || '').includes('先天命书')", timeout=6000)
                            # Switch to Destiny K-Line tab & verify canvas renders
                            page.click('[data-ai-topic="kline"]')
                            page.wait_for_selector("#baziKlineSection:not([hidden])")
                            kw = page.evaluate("document.querySelector('#baziKlineCanvas').width")
                            assert kw > 200, f"{vp_name} 人生 K 线 Canvas 未正常绘制: width={kw}"
                            # Switch to Dual-Person Synastry (Hepan) & run dual-chart analysis
                            page.click('[data-ai-topic="hepan"]')
                            page.wait_for_selector("#baziHepanSection:not([hidden])")
                            page.click("#hepanSubmitBtn")
                            page.wait_for_selector("#baziSynastrySummary:not([hidden])", timeout=6000)
                            assert "契合指数" in (page.text_content("#baziSynastrySummary") or ""), "双人合盘契合指数卡片未渲染"

                        tab_overflow = page.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
                        assert tab_overflow <= 1, f"{vp_name} result.html#{mode} 出现水平滚动溢出: {tab_overflow}px"

                    # 1b. Studio Workbench (/studio) light <-> dark theme toggle
                    page.goto(f"{base_url}/studio", wait_until="networkidle")
                    studio_overflow = page.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
                    assert studio_overflow <= 1, f"{vp_name} /studio 工作台出现水平滚动溢出: {studio_overflow}px"

                    page.click("#themeToggleBtn")
                    assert page.get_attribute("html", "data-theme") == "dark", "主题未能切换至 dark"
                    page.click("#themeToggleBtn")
                    assert page.get_attribute("html", "data-theme") == "light", "主题未能切回 light"

                    page.goto(f"{base_url}/view", wait_until="networkidle")
                    view_overflow = page.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
                    assert view_overflow <= 1, f"{vp_name} /view 出现水平溢出: {view_overflow}px"

                    for app in registered_apps:
                        app_id = app["id"]
                        entry = app.get("entry") or f"/apps/{app_id}/index.html"
                        page.goto(f"{base_url}{entry}", wait_until="networkidle")
                        app_overflow = page.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
                        assert app_overflow <= 1, f"子应用 {app_id} ({vp_name}) 水平溢出: {app_overflow}px"
                        assert not console_errors, f"子应用 {app_id} ({vp_name}) console.error: {console_errors}"
                        assert not page_errors, f"子应用 {app_id} ({vp_name}) pageerror: {page_errors}"
                        assert not bad_responses, f"子应用 {app_id} ({vp_name}) HTTP 错误: {bad_responses}"

                    context.close()

                print("✅ [4/6] 桌面端(1280x840)与手机端(390x844)八字排盘五视图、人生K线、双人合盘及工作台零报错零溢出检查通过")

                # 2. Real Office Apps E2E (.docx parsing, .xlsx multi-sheet pivot, weekly report generation)
                context = browser.new_context(viewport={"width": 1280, "height": 840})
                page = context.new_page()
                office_errors = []
                page.on("pageerror", lambda err: office_errors.append(str(err)))

                # 2a. Doc Copilot: upload real .docx & run AI extraction
                page.goto(f"{base_url}/apps/doc-copilot/index.html", wait_until="networkidle")
                page.set_input_files("#docFileInput", str(docx_path))
                page.wait_for_function("() => document.querySelector('#docSourceInput').value.includes('2026年度运营复盘专报')")
                assert "Q1渠道激励方案落地" in page.input_value("#docSourceInput"), ".docx 内嵌表格未能正确提取"
                page.click("#runAnalyzeBtn")
                page.wait_for_selector("#resultProse:not(.is-hidden)")
                assert len(page.text_content("#resultProse") or "") > 30, "Doc Copilot AI 提炼结果为空"

                # 2b. Data Insight: upload real multi-sheet .xlsx, verify KPI sum (850000+620000+530000 = 2,000,000) & AI report
                page.goto(f"{base_url}/apps/data-insight/index.html", wait_until="networkidle")
                page.set_input_files("#sheetFileInput", str(xlsx_path))
                page.wait_for_function("() => document.querySelector('#datasetTitle').textContent.includes('regional_revenue.xlsx')")
                kpi_sum_txt = page.text_content("#kpiSum") or ""
                assert "2,000,000" in kpi_sum_txt, f"Excel .xlsx 数值求和不正确: {kpi_sum_txt}"
                assert page.locator(".sheet-tab-btn").count() == 2, "Excel 多工作表标签未能正确识别"
                page.click("#generateInsightBtn")
                page.wait_for_selector("#aiReportProse:not(.is-hidden)")
                assert len(page.text_content("#aiReportProse") or "") > 30, "Data Insight AI 数据总结为空"

                # 2c. Report Writer: load sample & generate weekly report + save archive + 16:9 PPT slideshow & .pptx export
                page.goto(f"{base_url}/apps/report-writer/index.html", wait_until="networkidle")
                page.click("#sampleReportBtn")
                page.wait_for_selector("#draftProse:not(.is-hidden)")
                page.click("#saveArchiveBtn")
                assert page.locator("#archiveSelect option").count() == 2, "周报历史存档未写入"

                # Test 16:9 PPT deck generation, theme switch, fullscreen presentation & real .pptx binary export
                page.click("#generatePptDirectBtn")
                page.wait_for_selector("#pptViewContainer:not(.is-hidden)")
                assert page.locator(".slide-thumb-item").count() >= 3, "PPT 幻灯片缩略图未正常生成"
                page.select_option("#pptThemeSelect", "darkgold")
                page.click("#presentFullscreenBtn")
                page.wait_for_selector("#fullscreenOverlay:not(.is-hidden)")
                page.keyboard.press("Escape")
                page.wait_for_selector("#fullscreenOverlay", state="hidden")

                with page.expect_download() as dl_info:
                    page.click("#exportPptxBtn")
                download = dl_info.value
                dl_pptx_path = tmp_path / "exported_deck.pptx"
                download.save_as(str(dl_pptx_path))
                with zipfile.ZipFile(dl_pptx_path, "r") as zf:
                    namelist = zf.namelist()
                    assert "ppt/presentation.xml" in namelist and "ppt/slides/slide1.xml" in namelist, f"导出的 .pptx 结构缺失: {namelist}"
                    assert zf.testzip() is None, "导出的 .pptx ZIP CRC 校验异常"

                assert not office_errors, f"三大办公应用交互异常: {office_errors}"

                # 2d. Direct Drag & Drop onto Workspace Verification (both inside sub-app workspace & main studio workspace)
                import base64
                docx_b64 = base64.b64encode(docx_bytes).decode("ascii")
                xlsx_b64 = base64.b64encode(xlsx_bytes).decode("ascii")

                # Test dropping a .docx directly onto the Report Writer textarea (#rawNotesInput)
                page.evaluate(
                    """(b64) => {
                        const bin = atob(b64);
                        const u8 = new Uint8Array(bin.length);
                        for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
                        const dt = new DataTransfer();
                        dt.items.add(new File([u8], "dropped_into_report.docx", {
                            type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        }));
                        const target = document.querySelector("#rawNotesInput");
                        target.dispatchEvent(new DragEvent("drop", { bubbles: true, cancelable: true, dataTransfer: dt }));
                    }""",
                    docx_b64
                )
                page.wait_for_function("() => document.querySelector('#rawNotesInput').value.includes('2026年度运营复盘专报')")

                # Test dropping an .xlsx directly onto Main Studio Workspace Home (#workspaceHomeView) -> auto-opens Data Insight & loads spreadsheet!
                page.goto(f"{base_url}/studio", wait_until="networkidle")
                page.evaluate(
                    """(b64) => {
                        const bin = atob(b64);
                        const u8 = new Uint8Array(bin.length);
                        for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
                        const dt = new DataTransfer();
                        dt.items.add(new File([u8], "workspace_drop_revenue.xlsx", {
                            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        }));
                        const ws = document.querySelector("#workspaceHomeView");
                        ws.dispatchEvent(new DragEvent("drop", { bubbles: true, cancelable: true, dataTransfer: dt }));
                    }""",
                    xlsx_b64
                )
                page.wait_for_selector("#stageContainer:not(.is-hidden)")
                stage_frame = page.frame_locator("#appFrame")
                stage_frame.locator("#datasetTitle:has-text('workspace_drop_revenue.xlsx')").wait_for(timeout=6000)

                context.close()

                print("✅ [5/6] 三大办公应用真实 .docx/.xlsx 解析、透视核算与周报生成验收通过")

                # 3. Full Passcode Dialog + Sub-App Escalation + Office Files (.xlsx/.docx/.png/.mp4) CLI Download & Reply E2E
                res_pc = subprocess.run(
                    ["node", str(ROOT / "scripts" / "mailbox_cli.mjs"), "passcode", "set", "P2026", "--url", base_url],
                    capture_output=True, text=True, check=True
                )
                assert "已更新云端互动访问口令" in res_pc.stdout

                test_multipart_and_range_api(base_url, "P2026")

                context = browser.new_context(viewport={"width": 1280, "height": 840})
                page = context.new_page()
                collab_errors = []
                page.on("pageerror", lambda err: collab_errors.append(str(err)))

                page.goto(f"{base_url}/studio", wait_until="networkidle")
                # Open doc-copilot inside workbench stage and click "发至 AI 协作舱深度处理" to verify postMessage bridge
                page.locator('.app-card[data-app-id="doc-copilot"] .btn-primary').first.click()
                page.wait_for_selector("#stageContainer:not(.is-hidden)")
                frame = page.frame_locator("#appFrame")
                frame.locator("#escalateDocBtn").click()
                page.wait_for_selector("#collabPanel:not(.is-hidden)")
                assert page.input_value("#targetScopeSelect") == "doc-copilot", "子应用未能自动联动选中协作舱关联目标"

                # Sending message triggers passcode dialog -> unlock & auto-complete send
                page.fill("#chatInput", "请帮我把下面上传的年度复盘 Word 和各区营收 Excel 合并做成一个高管汇报看板")
                page.click("#sendMsgBtn")
                page.wait_for_selector("#passcodeModal:not(.is-hidden)")
                page.fill("#passcodeInput", "P2026")
                page.click("#submitPasscodeBtn")
                page.wait_for_selector("#passcodeModal", state="hidden")
                page.wait_for_selector(".msg-card.is-user")

                # Upload .docx + .xlsx + .png + .mp4 together
                page.set_input_files("#mediaFileInput", [str(docx_path), str(xlsx_path), str(img_path), str(vid_path)])
                page.wait_for_function(
                    "() => document.querySelectorAll('.stage-item').length === 4 && !document.querySelector('#sendMsgBtn').disabled"
                )
                page.fill("#chatInput", "附上原始 Word 文档、Excel 数据表、参考截图与操作视频")
                page.click("#sendMsgBtn")

                page.wait_for_selector(".att-img-btn img")
                page.wait_for_selector(".att-video-box video")
                page.wait_for_selector(".att-file-pill")
                badges = page.locator(".att-ext-badge").all_text_contents()
                assert "WORD" in badges and "EXCEL" in badges, f"聊天附件未展示 WORD/EXCEL 格式徽标: {badges}"

                # Dispatch to wake local sentinel
                page.wait_for_selector("#dispatchBanner", state="visible")
                page.click("#dispatchNowBtn")
                page.wait_for_selector("#dispatchBanner", state="hidden")

                res_pull = subprocess.run(
                    ["node", str(ROOT / "scripts" / "mailbox_cli.mjs"), "pull", "--pending", "--download", "--url", base_url],
                    capture_output=True, text=True, check=True
                )
                assert "PENDING_COUNT=2" in res_pull.stdout, f"期望 2 条待处理需求，实际:\n{res_pull.stdout}"
                assert "LOCAL_FILE:" in res_pull.stdout

                if cache_root.is_dir():
                    for p_dir in cache_root.iterdir():
                        if p_dir.name not in pre_existing_cache:
                            created_cache_dirs.append(p_dir)

                dl_docx = [f for d in created_cache_dirs for f in d.glob("*annual_review.docx")]
                dl_xlsx = [f for d in created_cache_dirs for f in d.glob("*regional_revenue.xlsx")]
                dl_png = [f for d in created_cache_dirs for f in d.glob("*table_screenshot.png")]
                dl_mp4 = [f for d in created_cache_dirs for f in d.glob("*workflow_demo.mp4")]
                assert len(dl_docx) == 1 and dl_docx[0].read_bytes() == docx_bytes, "下载的 .docx 与原文件字节不一致"
                assert len(dl_xlsx) == 1 and dl_xlsx[0].read_bytes() == xlsx_bytes, "下载的 .xlsx 与原文件字节不一致"
                assert len(dl_png) == 1 and dl_png[0].read_bytes() == img_bytes, "下载的 .png 与原图字节不一致"
                assert len(dl_mp4) == 1 and dl_mp4[0].read_bytes() == vid_bytes, "下载的 .mp4 与原视频字节不一致"

                subprocess.run(
                    [
                        "node", str(ROOT / "scripts" / "mailbox_cli.mjs"),
                        "reply", "--all-pending",
                        "--app", "data-insight",
                        "--badge", "已交付上线",
                        "--text", "已按你上传的 Word 与 Excel 完成合并分析并上线看板，请点击下方按钮打开查看。",
                        "--url", base_url
                    ],
                    capture_output=True, text=True, check=True
                )
                page.click("#refreshMailboxBtn")
                page.wait_for_selector(".msg-card.is-reply")
                assert "已按你上传的 Word 与 Excel 完成合并分析" in (page.text_content(".msg-card.is-reply .msg-text") or "")
                assert not collab_errors, f"协作舱流程异常: {collab_errors}"

                context.close()
                browser.close()

        print("✅ [6/6] 动态口令、子应用联动、Word/Excel/截图/视频上传落盘与 CLI 交付回信闭环全部通过！")
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=3)
        except subprocess.TimeoutExpired:
            proc.kill()
        for d in created_cache_dirs:
            shutil.rmtree(d, ignore_errors=True)
        if cache_root.is_dir() and not any(cache_root.iterdir()):
            cache_root.rmdir()


def main():
    apps = check_json_and_files()
    check_js_syntax()
    check_bazi_engine_accuracy()
    run_e2e_browser_checks(apps)
    print("\n🎉 全量自动化自检 100% PASS！")


if __name__ == "__main__":
    main()
