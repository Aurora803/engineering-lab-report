"""Exercise the reusable tools with a control simulation and optional DSP source."""

import argparse
from copy import deepcopy
import hashlib
import json
from pathlib import Path
import re
import subprocess
import sys
from zipfile import ZipFile
from xml.etree import ElementTree

from docx import Document
from PIL import Image
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from lxml import etree

from report import NS, audit, defaults, field, xml
from review import digest, facts_review, fingerprints, finish, review, scope_changes


HERE = Path(__file__).resolve().parent


def run(script, *args, succeeds=True):
    result = subprocess.run(
        [sys.executable, "-X", "utf8", str(HERE / script), *(str(arg) for arg in args)],
        check=False, text=True, capture_output=True, encoding="utf-8",
    )
    if (result.returncode == 0) != succeeds:
        raise RuntimeError(f"{script}: {result.returncode}\n{result.stdout}\n{result.stderr}")
    return result.stderr


def save_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def node(name, label, x, y, w, h, shape="process", evidence=""):
    return dict(id=name, label=label, x=x, y=y, w=w, h=h, shape=shape, evidence=evidence)


def edge(start, end, **settings):
    return {"from": start, "to": end, **settings}


def plots_and_diagrams(folder):
    evidence = "First-order simulation defined in smoke_test.py"
    control = {
        "kind": "flow", "source": evidence, "size": [600, 416],
        "nodes": [
            node("start", "开始", 211, 15, 178, 43, "terminal"),
            node("step", "计算下一采样值", 185, 91, 230, 50),
            node("limit", "达到采样上限？", 162, 180, 276, 98, "decision", "simulation loop below"),
            node("finish", "结束", 211, 340, 178, 43, "terminal"),
        ],
        "edges": [
            edge("start", "step"), edge("step", "limit"),
            edge("limit", "finish", label="是", label_at=[321, 312]),
            edge("limit", "step", exit="e", enter="e", via=[[525, 229], [525, 116]], label="否", label_at=[471, 210]),
        ],
    }
    run("draw.py", "diagram", save_json(folder / "flow.json", control), folder / "flow")
    control["edges"][-1]["label"] = ""
    assert "distinct labels" in run(
        "draw.py", "diagram", save_json(folder / "bad-flow.json", control), folder / "bad-flow", succeeds=False,
    )
    system = {
        "kind": "system", "source": evidence, "size": [620, 140],
        "nodes": [
            node("input", "阶跃输入", 15, 44, 145, 50),
            node("model", "一阶模型", 238, 44, 145, 50),
            node("logged", "输出记录", 459, 44, 145, 50),
        ],
        "edges": [edge("input", "model", exit="e", enter="w"), edge("model", "logged", exit="e", enter="w")],
    }
    run("draw.py", "diagram", save_json(folder / "system.json", system), folder / "system")
    # A schematic fixture, with no claim of a physically assembled circuit.
    wiring = {
        "kind": "wiring", "source": "Synthetic schematic fixture: J1.2 and TP1.1 share SENSE.",
        "size": [650, 145],
        "nodes": [node("j1", "J1 Connector", 12, 44, 152, 58), node("tp1", "TP1 Test point", 486, 44, 152, 58)],
        "edges": [edge("j1", "tp1", exit="e", enter="w", label="SENSE", label_at=[325, 38],
                       from_pin="J1.2", to_pin="TP1.1", evidence="Schematic fixture net SENSE")],
    }
    run("draw.py", "diagram", save_json(folder / "wiring.json", wiring), folder / "wiring")
    wiring["edges"][0]["to_pin"] = ""
    assert "both pins" in run(
        "draw.py", "diagram", save_json(folder / "bad-wiring.json", wiring), folder / "bad-wiring", succeeds=False,
    )
    csv = folder / "simulation.csv"
    output = 0.0
    rows = ["time,actuation,output"]
    for index in range(13):
        rows.append(f"{index * 0.25:.2f},1,{output:.6f}")
        output += 0.25 * (1 - output)
    csv.write_text("\n".join(rows), encoding="utf-8")
    run("draw.py", "plot", csv, folder / "response", "--x", "time", "--y", "actuation", "output",
        "--xlabel", "Time (s)", "--ylabel", "Normalized amplitude (1)", "--evidence", "simulation", "--source", evidence)
    missing = folder / "occluded.csv"
    missing.write_text("time,count\n0,0\n1,\n2,2\n", encoding="utf-8")
    options = ("--x", "time", "--y", "count", "--xlabel", "Time (s)", "--ylabel", "Count",
               "--evidence", "simulation", "--source", "Synthetic occlusion test")
    assert "line 3, column count" in run(
        "draw.py", "plot", missing, folder / "strict", *options, succeeds=False,
    )
    for mode in ("line", "scatter"):
        run("draw.py", "plot", missing, folder / mode, *options, "--allow-missing-y", "--mode", mode)
    missing.write_text("time,count\n0,0\n,2\n", encoding="utf-8")
    assert "line 3, column time" in run(
        "draw.py", "plot", missing, folder / "bad-time", *options, "--allow-missing-y", succeeds=False,
    )
    for stem in ("flow", "system", "wiring", "response"):
        with Image.open(folder / f"{stem}.png") as image:
            assert image.width >= 1700 and image.info["dpi"][0] > 299
        assert ElementTree.parse(folder / f"{stem}.svg").getroot().tag == "{http://www.w3.org/2000/svg}svg"
    assert "node_limit" in (folder / "flow.mmd").read_text(encoding="utf-8")


def word_document(folder):
    template = folder / "template.docx"
    document = Document()
    defaults(document, {})
    document.add_paragraph("一阶系统模型实验", style="Title")
    document.add_paragraph("自动控制原理 · 软件仿真")
    document.add_page_break()
    document.add_paragraph("{{REPORT_BODY}}")
    document.save(template)
    original = hashlib.sha256(template.read_bytes()).digest()
    manifest = {
        "template": template.name,
        "layout": {"toc": True, "superscript_citations": True},
        "labels": {"contents": "目录", "figure": "图", "table": "表", "bibliography": "模型来源"},
        "blocks": [
            {"type": "heading", "text": "实验方法"},
            {"type": "text", "text": "按固定采样间隔计算离散响应。递推方法见脚本{{cite:1}}。采样流程见{{fig:flow}}。",
             "keep_with_next": True},
            {"type": "figure", "id": "flow", "path": "flow.png", "width_mm": 122, "caption": "仿真采样流程"},
            {"type": "page_break"},
            {"type": "heading", "text": "仿真结果"},
            {"type": "text", "text": "图中数据由软件求得。以采样间隔 Δt = 0.25 s 和时间常数 τ = 1 s 计算比例 α。"},
            {"type": "equation", "prefix": "α = ", "fraction": ["Δt", "τ"]},
            {"type": "text", "text": "归一化响应见{{fig:response}}，采样设置见{{tbl:settings}}。数组 Keys[1][1] 为格式检查文本。",
             "keep_with_next": True},
            {"type": "figure", "id": "response", "path": "response.png", "width_mm": 125, "caption": "阶跃输入与一阶模型仿真响应"},
            {"type": "table", "id": "settings", "caption": "采样设置", "header": ["参数", "值", "单位"],
             "rows": [["采样间隔", "0.25", "s"], ["时间常数", "1", "s"]]},
        ],
        "references": ["本 Skill 附带的 smoke_test.py，plots_and_diagrams 函数。"],
    }
    docx = folder / "control.docx"
    run("report.py", "build", save_json(folder / "report.json", manifest), docx)
    stats = audit(docx)
    assert not stats["unresolved_local_targets"] and not stats["unresolved_template_tokens"]
    assert not stats["superscript_array_indices"]
    assert stats["native_toc_fields"] == stats["equations"] == 1
    assert stats["native_caption_fields"] == stats["cross_reference_fields"] == 3
    assert stats["superscript_bracket_runs"] == ["[1]"]
    assert stats["images"] == 2 and stats["tables"] == 1
    assert hashlib.sha256(template.read_bytes()).digest() == original
    result = Document(docx)
    assert result.paragraphs[0].text == "一阶系统模型实验"
    table = result.tables[0]
    assert table._tbl.xpath("./w:tblPr/w:tblBorders/w:top/@w:sz") == ["12"]
    assert table.rows[0].cells[0]._tc.xpath("./w:tcPr/w:tcBorders/w:bottom/@w:sz") == ["6"]
    manifest.pop("template")
    manifest["title"] = "一阶系统模型仿真"
    manifest["layout"]["page_numbers"] = True
    fresh = folder / "fresh.docx"
    run("report.py", "build", save_json(folder / "fresh.json", manifest), fresh)
    assert audit(fresh)["native_page_fields"] == 1


def dsp_case(project, folder):
    def ctext(name):
        return (project / "source" / name).read_bytes().decode("utf-8-sig")

    main = ctext("main.c")
    isr = ctext("DSP28_DefaultIsr.c")
    ev = ctext("DSP28_Ev.c")
    clock = ctext("DSP28_SysCtrl.c")
    key = ctext("Key.c")
    ordered = r"InterruptCount\s*==\s*1.*?InterruptCount\s*=\s*0;.*?Key_Scan\(\);.*?switch\s*\(Key_value\)"
    assert re.search(ordered, main, re.S)
    assert re.search(r"CpuTimer0\.InterruptCount\s*=\s*1;", isr)
    assert re.findall(r"\bcase\s+(\d+)\s*:", main) == list("12345678")
    assert re.search(r"default:\s*LockPWM\(\);", main)
    assert re.search(r"ConfigCpuTimer\(&CpuTimer0,\s*150,\s*100000\)", main)
    assert re.search(r"Keys\[3\]\[3\]\s*=\s*\{\s*1\s*,.*?,\s*9\s*\}", main)
    assert re.search(r"PLLCR\s*=\s*0xA;", clock) and re.search(r"HISPCP\.all\s*=\s*0x0001;", clock)
    assert re.search(r"TMODE\s*=\s*1;", ev) and re.search(r"\bTPS\s*=\s*2;", ev)
    assert re.search(r"^\s*EvaRegs\.T1PR\s*=\s*0x8AB7;", ev, re.M)
    assert re.search(r"GPAQUAL\.all\s*=\s*0x02;", key)
    timer_hz = 30e6 * 10 / 2 / 2 / 4
    assert round(timer_hz / (2 * 0x8AB7), 2) == 264.00
    values = re.findall(r"case\s+\d+:\s*UnLockPWM\(\);\s*EvaRegs\.T1PR\s*=\s*(0x[\dA-F]+);\s*EvaRegs\.CMPR1\s*=\s*(0x[\dA-F]+)", main)
    assert len(values) == 8
    periods = [int(period, 16) for period, _ in values]
    assert periods == sorted(periods, reverse=True)
    for period, compare in values:
        assert abs(int(period, 16) - 2 * int(compare, 16)) <= 1
    frequencies = [round(timer_hz / (2 * period), 2) for period in periods]
    assert frequencies == [264.46, 297.71, 330.11, 352.44, 396.07, 440.76, 495.01, 530.86]
    linker = (project / "CMD" / "SRAM.cmd").read_text(encoding="utf-8-sig")
    assert re.search(r"PRAMH0\s*:\s*origin\s*=\s*0x3f8000", linker, re.I)
    assert re.search(r"\.text\s*:\s*>\s*PRAMH0", linker)
    assert re.search(r"delay_loop\(50\);\s*i\s*=[^\n]*\n\s*if\s*\(i == 0\)", key)
    assert re.search(r"delay_loop\(100\);\s*i\s*=[^\n]*\n\s*if\s*\(i == 0\)", key)
    assert re.search(r"\}\s*(?://[^\n]*\n\s*)*Key_value\s*=\s*Keys\[y\]\[x\]", key)
    spec = {
        "kind": "flow", "source": "source/Key.c, Key_Scan, initial and confirmation readings",
        "size": [820, 790],
        "nodes": [
            node("start", "开始", 245, 12, 190, 44, "terminal"),
            node("init", "清零 → Lin_Vout() → delay_loop(50) → 读 i", 100, 79, 480, 54),
            node("first", "初检 i == 0？", 190, 157, 300, 88, "decision", "Key.c, first if"),
            node("read", "delay_loop(100) → 再读 i", 182, 272, 316, 54),
            node("second", "复检 i == 0？", 190, 350, 300, 88, "decision", "Key.c, nested if"),
            node("scan", "依次判行 → Lout_Vin() → delay_loop(50)\n依次判列，后命中覆盖先命中", 102, 466, 476, 72),
            node("lookup", "Key_value = Keys[y][x]", 153, 572, 374, 60),
            node("finish", "结束", 252, 689, 176, 46, "terminal"),
        ],
        "edges": [
            edge("start", "init"), edge("init", "first"),
            edge("first", "read", label="是", label_at=[362, 255]),
            edge("first", "finish", exit="e", enter="e", via=[[760, 201], [760, 712]],
                 label="否，键值为 0", label_at=[614, 184]),
            edge("read", "second"),
            edge("second", "scan", label="是", label_at=[362, 452]),
            edge("second", "lookup", exit="e", enter="e", via=[[636, 394], [636, 602]],
                 label="否，x = y = 0", label_at=[568, 373]),
            edge("scan", "lookup"), edge("lookup", "finish"),
        ],
    }
    run("draw.py", "diagram", save_json(folder / "dsp-key-scan.json", spec), folder / "dsp-key-scan")


def delivery_cases(folder):
    source = folder / "course.docx"
    filled = folder / "filled.docx"
    blank = Document()
    blank.add_paragraph("Course cover")
    value = blank.add_paragraph()
    field_run = value.add_run("{{STUDENT}}")
    field_run.bold = True
    blank.add_paragraph("Fixed date")
    blank.add_section(WD_SECTION.NEW_PAGE)
    blank.add_paragraph("{{REPORT_BODY}}")
    blank.save(source)
    checksum = hashlib.sha256(source.read_bytes()).digest()
    spec = {"template": source.name, "blocks": []}
    manifest = save_json(folder / "cover.json", spec)
    baseline = folder / "course-copy.docx"
    run("report.py", "build", manifest, baseline, "--course-template", source)
    fields = [{"placeholder": "{{STUDENT}}", "value": "Student A", "center": True}]
    spec["cover_fields"] = fields
    run("report.py", "build", save_json(manifest, spec), filled, "--course-template", source)
    spec.pop("template")
    assert "course template was declared" in run(
        "report.py", "build", save_json(manifest, spec), folder / "fallback.docx",
        "--course-template", source, succeeds=False,
    )
    assert "new output path" in run("report.py", "build", manifest, filled, succeeds=False)
    assert hashlib.sha256(source.read_bytes()).digest() == checksum
    assert Document(filled).paragraphs[1].runs[0].bold
    scope = [{"paragraph": 2, "before": "{{STUDENT}}", "after": "Student A", "alignment": "center"}]
    assert not scope_changes(baseline, filled, scope)
    wrong = Document(filled)
    wrong.paragraphs[2].runs[0].text = "Unexpected date edit"
    tampered = folder / "tampered.docx"
    wrong.save(tampered)
    assert scope_changes(baseline, tampered, scope)
    print("PASS: original template inheritance; authorized field fill, alignment and unauthorized edit detection")

    manifest = save_json(folder / "citations.json", {
        "references": ["Source A [2026-11-19]", "Source B"],
        "blocks": [
            {"type": "text", "text": "Text {{cite:1}} with code Keys[1][1]"},
            {"type": "table", "id": "sample", "caption": "Caption {{cite:2}}",
             "header": ["Column"], "rows": [["Cell {{cite:1}}"]]},
        ],
    })
    citations = folder / "citations.docx"
    run("report.py", "build", manifest, citations)
    good = audit(citations, ["References"])
    assert not good["citation_issues"] and len(good["numeric_citations"]) == 3
    doc = Document(citations)
    anchor = doc.paragraphs[0]
    anchor.add_run(". See also ")
    for symbol in ("［", "２"):
        anchor.add_run(symbol).font.superscript = True
    inherited = doc.styles.add_style("Citation test", WD_STYLE_TYPE.CHARACTER)
    inherited.font.superscript = True
    anchor.add_run("］", style=inherited)
    split = folder / "split.docx"
    doc.save(split)
    assert not audit(split, ["References"])["citation_issues"]
    anchor.runs[-1].style = "Default Paragraph Font"
    anchor.add_run(" Dangling [17]")
    bad = folder / "bad-citations.docx"
    doc.save(bad)
    issues = audit(bad, ["References"])["citation_issues"]
    assert any("[17]" in issue and "Missing" in issue for issue in issues)
    assert any("[2]" in issue and "superscript" in issue for issue in issues)
    assert not audit(bad)["superscript_array_indices"]
    print("PASS: shared citation renderer, real superscript, split full-width markers and dangling numbers")

    fact = {"claim": "Output commands", "category": "implementation", "source": "controller.c",
            "source_location": "handler, locations 11–13", "version": "fixture",
            "value": 3, "unit": "commands", "count_basis": "Every explicit write in handler",
            "required_roles": ["body", "figure", "caption"],
            "occurrences": [{"role": role, "location": f"fixture {role}", "value": 3, "unit": "commands"}
                            for role in ("body", "figure", "caption")]}
    assert finish(facts_review([fact], None, []))["status"] == "PASS"
    wrong_fact = deepcopy(fact)
    wrong_fact["occurrences"][2]["value"] = 4
    assert finish(facts_review([wrong_fact], None, []))["status"] == "FAIL"
    assert finish(facts_review([], None, []))["status"] == "MANUAL_REQUIRED"
    (folder / "controller.c").write_text("void handler() { write(1); write(2); write(3); }\n", encoding="utf-8")
    graph = folder / "flow-description.json"
    save_json(graph, {"label": "3 commands"})
    fact["source_quote"] = "write(1); write(2); write(3);"
    fact["occurrences"][0]["quote"] = "The handler executes 3 commands."
    fact["occurrences"][1].update({"artifact": graph.name, "quote": "3 commands"})
    fact["occurrences"][2]["quote"] = "Figure 1. 3 commands"
    paragraphs = ["The handler executes 3 commands.", "Figure 1. 3 commands"]
    assert finish(facts_review([fact], None, [], paragraphs, folder))["status"] == "PASS"
    paragraphs[-1] = "Figure 1. 4 commands"
    assert finish(facts_review([fact], None, [], paragraphs, folder))["status"] == "FAIL"
    print("PASS: recorded source/figure/caption/body agreement; mismatch and missing evidence blocked")


def powershell_exe():
    for name in ("pwsh", "powershell"):
        try:
            probe = subprocess.run(
                [name, "-NoProfile", "-Command", "$PSVersionTable.PSVersion.Major"],
                capture_output=True, check=False,
            )
        except FileNotFoundError:
            continue
        if probe.returncode == 0:
            return name
    raise RuntimeError("A PowerShell executable is required for the --word regression.")


def decode_error(data):
    for encoding in ("utf-8", "gbk", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def word_cases(folder):
    def render(path, checks, directory, preserve=False):
        command = [powershell_exe(), "-NoProfile", "-File", str(HERE / "render-word.ps1"),
                   "-Docx", str(path), "-OutputDir", str(directory), "-Checks", str(checks)]
        if preserve:
            command.append("-PreserveFields")
        try:
            process = subprocess.run(command, capture_output=True, timeout=600)
        except subprocess.TimeoutExpired:
            raise RuntimeError(
                "Word render timed out after 600s: Word's PDF export did not return. "
                "End the background WINWORD process and treat the page check as MANUAL_REQUIRED."
            ) from None
        if process.returncode:
            raise RuntimeError(decode_error(process.stderr))
        return json.loads((directory / f"{path.stem}.word-checks.json").read_text(encoding="utf-8-sig"))["results"]

    doc = Document()
    doc.add_paragraph("Course Cover")
    date = doc.add_paragraph("Date on Cover")
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.footer.is_linked_to_previous = False
    section._sectPr.append(xml("w:pgNumType", {"w:start": 1}))
    field(section.footer.paragraphs[0], "PAGE", "1")
    field(doc.add_paragraph(), 'TOC \\o "1-3" \\h \\z \\u', "Contents")
    doc.add_heading("Regression Body Heading", 1)
    doc.add_paragraph("A populated body.")
    source = folder / "paginated.docx"
    doc.save(source)
    checks = save_json(folder / "word-expectations.json", {
        "toc": True, "cover": {"page": 1, "date": "Date on Cover", "contains": ["Course Cover"]},
        "body": {"heading": "Regression Body Heading", "physical": 2, "displayed": 1},
    })
    out = folder / "word-good"
    values = render(source, checks, out)
    assert {item["id"] for item in values} == {"cover", "body", "toc"} and all(
        item["status"] == "PASS" for item in values
    ), values
    final = out / "paginated.updated.docx"
    gate = {"mode": "new", "docx": str(final), "word_checks": str(checks),
            "word_receipt": str(out / "paginated.word-checks.json"),
            "no_facts": "Layout-only regression fixture", "citations": {"not_applicable": "Fixture"},
            "reviewed_sha256": digest(final),
            "manual": {name: {"status": "NOT_APPLICABLE" if name == "template" else "PASS",
                              "reviewer": "Regression fixture", "detail": "Synthetic attestation to exercise the gate"}
                       for name in ("template", "evidence", "visual")}}
    gate_path = folder / "gate.json"
    gate["reviewed_inputs_sha256"] = fingerprints(gate_path, gate)["inputs_sha256"]
    assert review(save_json(gate_path, gate))["status"] == "MANUAL_REQUIRED"
    gate["requirements"] = [{"requirement": "Show the body heading", "sources": [
        {"file": str(checks), "locator": "body.heading"}], "report_quote": "Absent passage"}]
    gate["reviewed_inputs_sha256"] = fingerprints(gate_path, gate)["inputs_sha256"]
    assert review(save_json(gate_path, gate))["status"] == "FAIL"
    gate["requirements"][0]["report_quote"] = "Regression Body Heading"
    gate["reviewed_inputs_sha256"] = fingerprints(gate_path, gate)["inputs_sha256"]
    assert review(save_json(gate_path, gate))["status"] == "PASS"
    layout_gate = deepcopy(gate)
    layout_gate["manual"]["template"]["status"] = "PASS"
    def check_template(original):
        layout_gate["template_sources"] = {role: {"path": str(original), "sha256": digest(original)}
                                           for role in ("course_template", "template")}
        layout_gate["reviewed_inputs_sha256"] = fingerprints(gate_path, layout_gate)["inputs_sha256"]
        outcome = review(save_json(gate_path, layout_gate))
        return next(item for item in outcome["checks"] if item["check"] == "template_layout")

    assert check_template(source)["status"] == "PASS"
    extra_section = folder / "extra-template-section.docx"
    original = Document(source)
    original.add_section(WD_SECTION.NEW_PAGE)
    original.save(extra_section)
    assert check_template(extra_section)["status"] == "MANUAL_REQUIRED"
    deeper_toc = folder / "different-template-toc.docx"
    original = Document(source)
    toc_field = next(node for node in original._element.xpath(".//w:instrText") if "TOC" in node.text)
    toc_field.text = ' TOC \\o "1-9" \\h '
    original.save(deeper_toc)
    assert check_template(deeper_toc)["status"] == "MANUAL_REQUIRED"
    print("PASS: requirement mapping, section loss and TOC depth regressions")
    record = folder / "bound-evidence.txt"
    record.write_text("Original evidence", encoding="utf-8")
    gate["evidence_files"] = [record.name]
    gate["reviewed_inputs_sha256"] = fingerprints(gate_path, gate)["inputs_sha256"]
    assert review(save_json(gate_path, gate))["status"] == "PASS"
    record.write_text("Changed evidence", encoding="utf-8")
    assert review(gate_path)["status"] == "MANUAL_REQUIRED"
    record.write_text("Original evidence", encoding="utf-8")
    gate["manual"]["visual"]["reviewer"] = "   "
    assert review(save_json(gate_path, gate))["status"] == "MANUAL_REQUIRED"
    gate["manual"].pop("visual")
    assert review(save_json(gate_path, gate))["status"] == "MANUAL_REQUIRED"
    gate["findings"] = [{"severity": "Critical", "detail": "Synthetic unresolved evidence problem"}]
    assert review(save_json(gate_path, gate))["status"] == "FAIL"
    # Change the actual cached TOC value but keep its bookmark and the body layout.
    stale = folder / "stale-toc.docx"
    with ZipFile(out / "paginated.updated.docx") as before, ZipFile(stale, "x") as after:
        for name in before.namelist():
            data = before.read(name)
            if name == "word/document.xml":
                root = etree.fromstring(data)
                markers = root.xpath("//w:hyperlink[@w:anchor]//w:t[text()='1']", namespaces=NS)
                if not markers:
                    markers = root.xpath("//w:p[w:pPr/w:pStyle[@w:val='TOC1']]//w:t[text()='1']", namespaces=NS)
                assert len(markers) == 1
                markers[0].text = "99"
                data = etree.tostring(root)
            after.writestr(name, data)
    stale_checks = render(stale, checks, folder / "word-stale", preserve=True)
    assert any(item["id"] == "toc" and item["status"] == "FAIL" for item in stale_checks), stale_checks
    gate.pop("findings")
    gate["docx"] = str(stale)
    assert review(save_json(gate_path, gate))["status"] == "FAIL"
    bad_number = save_json(folder / "wrong-number.json", {
        "toc": True, "body": {"heading": "Regression Body Heading", "physical": 2, "displayed": 2},
    })
    values = render(out / "paginated.updated.docx", bad_number, folder / "word-number", preserve=True)
    assert any(item["id"] == "body" and item["status"] == "FAIL" for item in values), values
    date.paragraph_format.page_break_before = True
    overflow = folder / "cover-overflow.docx"
    doc.save(overflow)
    values = render(overflow, checks, folder / "word-overflow")
    assert any(item["id"] == "cover" and item["status"] == "FAIL" for item in values), values
    print("PASS: Word pagination, TOC jumps, stale cached page, restarted page number and date overflow")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--dsp-project", type=Path, help="optional, expected DSP revision described in references/dsp-case.md")
    parser.add_argument("--word", action="store_true", help="run real Word/Poppler pagination regressions on Windows")
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    plots_and_diagrams(args.output)
    word_document(args.output)
    delivery_cases(args.output)
    if args.word:
        word_cases(args.output)
    if args.dsp_project:
        dsp_case(args.dsp_project, args.output)
    print(f"Smoke tests passed. Outputs: {args.output}")


if __name__ == "__main__":
    main()
