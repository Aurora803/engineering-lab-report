"""Check an exact DOCX against its evidence and Word layout review."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from lxml import etree
from docx.oxml.ns import qn

from report import NS, audit


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def nonblank(value):
    return isinstance(value, str) and bool(value.strip())


def read_json(path):
    def reject_constant(value):
        raise ValueError(f"Invalid JSON number: {value}")

    def unique_fields(pairs):
        data = dict(pairs)
        if len(data) != len(pairs):
            raise ValueError("Duplicate JSON field")
        return data

    return json.loads(path.read_text(encoding="utf-8-sig"), parse_constant=reject_constant,
                      object_pairs_hook=unique_fields)


def fingerprints(path, spec):
    """Bind the acceptance policy and available evidence paths to the attestation."""
    policy = {key: value for key, value in spec.items()
              if key not in ("manual", "reviewed_sha256", "reviewed_inputs_sha256")}
    folder = path.parent
    inputs = {key for key in (spec.get("word_checks"), spec.get("word_receipt")) if key}
    inputs.update(spec.get("evidence_files", []))
    for requirement in spec.get("requirements", []):
        inputs.update(item["file"] for item in requirement.get("sources", []) if item.get("file"))
    inputs.update(item["path"] for item in spec.get("template_sources", {}).values() if item.get("path"))
    scope = spec.get("scope", {})
    inputs.update(scope[key] for key in ("baseline", "baseline_word_receipt") if scope.get(key))
    for fact in spec.get("facts", []):
        source = fact.get("source")
        if source and (fact.get("source_quote") or (folder / source).is_file()):
            inputs.add(source)
        inputs.update(item["artifact"] for item in fact.get("occurrences", []) if item.get("artifact"))
    for conflict in spec.get("conflicts", []):
        inputs.update(item["source"] for item in conflict.get("sources", [])
                      if item.get("source") and (folder / item["source"]).is_file())
    hashes = {name: digest(folder / name) for name in sorted(inputs)}
    binding = json.dumps({"policy": policy, "files": hashes}, sort_keys=True, allow_nan=False)
    return {"docx_sha256": digest(folder / spec["docx"]),
            "inputs_sha256": sha256(binding.encode("utf-8")).hexdigest()}


def result(name, status, detail, severity="Major"):
    return {"check": name, "status": status, "severity": severity, "detail": detail}


def course_coverage(rows, texts):
    if not rows:
        return result("requirements", "MANUAL_REQUIRED", "Map the course requirements to the delivered text")
    for row in rows:
        if (not all(nonblank(row.get(k)) for k in ("requirement", "report_quote"))
                or not row.get("sources") or not all(nonblank(s.get("file")) and nonblank(s.get("locator"))
                                                      for s in row["sources"])):
            return result("requirements", "MANUAL_REQUIRED", "Missing requirement, source locator or report passage")
        if not any(row["report_quote"] in text for text in texts):
            return result("requirements", "FAIL", f"Missing report passage for {row['requirement']}")
    return result("requirements", "PASS", f"{len(rows)} mapped passages present; coverage assessed in evidence review")


def section_numbering(root):
    sections = root.xpath("/w:document/w:body/w:p/w:pPr/w:sectPr | /w:document/w:body/w:sectPr", namespaces=NS)
    def setting(section, path, default):
        values = section.xpath(path, namespaces=NS)
        return values[0] if values else default
    return [(setting(s, "./w:type/@w:val", "nextPage"), setting(s, "./w:pgNumType/@w:fmt", "decimal"),
             setting(s, "./w:pgNumType/@w:start", "continue")) for s in sections]


def template_layout(root):
    instructions = "".join(root.xpath("//w:instrText/text() | //w:fldSimple/@w:instr", namespaces=NS))
    ranges = re.findall(r'\bTOC\b(?:(?!\b(?:TOC|PAGEREF|REF)\b).)*?\\o\s+"?(\d+-\d+)', instructions, re.I | re.S)
    return {"sections": section_numbering(root), "toc_outline_ranges": ranges}


def scope_changes(before, after, authorized):
    """Compare package parts and mask only the allowed text and paragraph alignment."""
    main = "word/document.xml"
    with ZipFile(before) as old, ZipFile(after) as new:
        if set(old.namelist()) != set(new.namelist()):
            return ["DOCX package parts differ"]
        changed = [name for name in old.namelist() if name != main and old.read(name) != new.read(name)]
        roots = [etree.fromstring(archive.read(main)) for archive in (old, new)]
    paragraphs = [root.xpath("//w:body//w:p", namespaces=NS) for root in roots]
    if len(paragraphs[0]) != len(paragraphs[1]):
        return [*changed, "Paragraph count changed"]
    positions = set()
    for field in authorized:
        index = field["paragraph"]
        if not isinstance(index, int) or index in positions or not 1 <= index <= len(paragraphs[0]):
            raise ValueError(f"Invalid or duplicate scoped paragraph: {index}")
        positions.add(index)
        prior, current = (items[index - 1] for items in paragraphs)
        texts = [p.xpath(".//w:t", namespaces=NS) for p in (prior, current)]
        for role, nodes in zip(("before", "after"), texts, strict=True):
            if "".join(n.text or "" for n in nodes) != field[role]:
                changed.append(f"Paragraph {index}: wrong {role} field text")
        for nodes in texts:
            for node in nodes:
                node.text = "_"
        if "alignment" in field:
            key = "w:val"
            for p in (prior, current):
                settings = p.xpath("./w:pPr/w:jc", namespaces=NS)
                if p is current and [node.get(qn(key)) for node in settings] != [field["alignment"]]:
                    changed.append(f"Paragraph {index}: wrong alignment")
                for node in settings:
                    node.getparent().remove(node)
                for props in p.xpath("./w:pPr", namespaces=NS):
                    if not len(props) and not props.attrib:
                        p.remove(props)
    if etree.tostring(roots[0], method="c14n") != etree.tostring(roots[1], method="c14n"):
        changed.append("Main document changed outside authorized text and alignment")
    return changed


def facts_review(facts, no_facts, conflicts, texts=None, folder=None):
    checks = []
    for conflict in conflicts:
        if type(conflict.get("material", True)) is not bool:
            raise ValueError("Conflict material must be a JSON boolean")
        adopted = conflict.get("adopted")
        resolved_value = nonblank(adopted) or type(adopted) in (int, float)
        unresolved = bool(conflict.get("unresolved")) or not resolved_value
        complete = bool(conflict.get("sources")) and all(nonblank(conflict.get(k)) for k in ("basis", "report_location"))
        complete = complete and len(conflict["sources"]) >= 2 and all(
            all(nonblank(source.get(k)) for k in ("source", "version", "locator")) for source in conflict["sources"]
        )
        if not complete or (unresolved and (conflict.get("material", True) or not nonblank(conflict.get("unresolved")))):
            checks.append(result("conflict", "MANUAL_REQUIRED", "Record both versions, basis, report location and unresolved impact"))
    if not facts:
        status = "NOT_APPLICABLE" if nonblank(no_facts) else "MANUAL_REQUIRED"
        return [*checks, result("facts", status, no_facts or "Record the key technical claims")]
    categories = {"theory", "simulation", "implementation", "measurement", "proposal", "user_observation", "specification"}
    for fact in facts:
        start = len(checks)
        name = fact.get("claim", "Unnamed technical claim")
        required = ("claim", "category", "source", "version", "source_location", "unit", "count_basis")
        if (any(not nonblank(fact.get(key)) for key in required)
                or type(fact.get("value")) not in (str, int, float)
                or (isinstance(fact["value"], str) and not nonblank(fact["value"]))
                or fact.get("category") not in categories
                or (fact["category"] == "theory" and not nonblank(fact.get("formula")))):
            checks.append(result("fact", "MANUAL_REQUIRED", f"{name}: missing technical evidence or calculation details"))
            continue
        occurrences = fact.get("occurrences", [])
        roles = {o.get("role") for o in occurrences if o.get("location")}
        if not set(fact.get("required_roles", ["body"])).issubset(roles) or not occurrences:
            checks.append(result("fact", "MANUAL_REQUIRED", f"{name}: record all required report locations"))
            continue
        if folder is not None and fact.get("source_quote"):
            raw = (folder / fact["source"]).read_text(encoding=fact.get("source_encoding", "utf-8-sig"))
            if fact["source_quote"] not in raw:
                checks.append(result("fact", "FAIL", f"{name}: source quote missing from the identified source"))
        for item in occurrences:
            if not item.get("role") or not item.get("location") or "value" not in item or not item.get("unit"):
                checks.append(result("fact", "MANUAL_REQUIRED", f"{name}: incomplete occurrence"))
            elif (type(item["value"]) not in (str, int, float)
                  or item["value"] != fact["value"] or item["unit"] != fact["unit"]):
                checks.append(result("fact", "FAIL", f"{name}: {item['role']} at {item['location']} disagrees with source value/unit"))
            if texts is not None and item.get("quote"):
                available = texts
                if item.get("artifact"):
                    available = [(folder / item["artifact"]).read_text(encoding="utf-8-sig")]
                if not any(item["quote"] in text for text in available):
                    checks.append(result("fact", "FAIL", f"{name}: quote missing at {item['location']}"))
        if len(checks) == start:
            checks.append(result("fact", "PASS", f"{name}: recorded values and units agree"))
    return checks


def finish(checks):
    status = "PASS"
    if any(item["status"] == "FAIL" and item["severity"] in ("Critical", "Major") for item in checks):
        status = "FAIL"
    elif any(item["status"] == "MANUAL_REQUIRED" for item in checks):
        status = "MANUAL_REQUIRED"
    return {"status": status, "checks": checks}


def rendered_files_match(receipt, word):
    pdf = receipt.parent / word.get("pdf_name", "")
    if not pdf.is_file() or digest(pdf) != word.get("pdf_sha256"):
        return False
    pages = {}
    for file in receipt.parent.glob("page-*.png"):
        number = re.fullmatch(r"page-(\d+)", file.stem)
        if number:
            pages[str(int(number[1]))] = digest(file)
    return bool(pages) and len(pages) == word.get("pages") and pages == word.get("page_sha256")


def review(path):
    spec = read_json(path)
    folder = path.parent
    docx = folder / spec["docx"]
    identity = digest(docx)
    checks = []
    manual = spec.get("manual", {})
    if spec["mode"] not in ("new", "revision"):
        raise ValueError("Review mode must be new or revision")
    citations = spec.get("citations", {})
    headings = citations.get("headings")
    reason = citations.get("not_applicable")
    if (reason and not nonblank(reason)) or (reason and headings):
        raise ValueError("Use either citation headings or a reason for inapplicability")
    if headings is not None and (not isinstance(headings, list) or not headings or not all(map(nonblank, headings))):
        raise ValueError("Citation headings must be a nonempty list of names")
    if type(citations.get("superscript", True)) is not bool:
        raise ValueError("Citation superscript must be a JSON boolean")

    def attested(name, permitted):
        entry = manual.get(name, {})
        if (spec.get("reviewed_sha256") == identity and spec.get("reviewed_inputs_sha256") == binding
                and nonblank(entry.get("reviewer")) and nonblank(entry.get("detail"))
                and entry.get("status") in permitted):
            return entry["status"], f"{entry['reviewer']}: {entry['detail']}"
        return "MANUAL_REQUIRED", "Needs a reviewer and evidence bound to current DOCX and inputs"
    try:
        with ZipFile(docx) as package:
            bad = package.testzip()
            if bad:
                return finish([result("docx_integrity", "FAIL", f"Corrupt package part: {bad}", "Critical")])
            root = etree.fromstring(package.read("word/document.xml"))
        stats = audit(docx, headings, citations.get("superscript", True))
    except (BadZipFile, KeyError, etree.XMLSyntaxError) as error:
        return finish([result("docx_integrity", "FAIL", str(error), "Critical")])
    binding = fingerprints(path, spec)["inputs_sha256"]
    texts = ["".join(para.xpath(".//w:t/text()", namespaces=NS))
             for para in root.xpath("//w:body//w:p", namespaces=NS)]
    structural = [message for key in ("unresolved_local_targets", "unresolved_relationships",
                                     "unresolved_template_tokens", "superscript_array_indices")
                  for message in stats[key]]
    checks.append(result("docx_structure", "FAIL" if structural else "PASS", structural))
    if headings:
        issues = stats["citation_issues"]
        if not stats["bibliography_numbers"] or not (stats["numeric_citations"] or stats["citation_manual"]):
            issues.append("Expected numeric citations and a readable numbered bibliography")
        checks.append(result("citations", "FAIL" if issues else "PASS", issues))
        if stats["citation_manual"]:
            status, detail = attested("citation_context", ("PASS", "FAIL"))
            checks.append(result("citation_context", status, [*stats["citation_manual"], detail]))
    else:
        checks.append(result("citations", "NOT_APPLICABLE" if reason else "MANUAL_REQUIRED",
                             reason or "Specify the numeric citation policy or explain its inapplicability"))

    word = None
    if spec.get("word_receipt") and spec.get("word_checks"):
        expectation = folder / spec["word_checks"]
        receipt = folder / spec["word_receipt"]
        word = read_json(receipt)
        if word["docx_sha256"] != identity or word["checks_sha256"] != digest(expectation):
            checks.append(result("word_layout", "FAIL", "Word evidence refers to different DOCX or expectations"))
            word = None
        else:
            if not rendered_files_match(receipt, word):
                checks.append(result("word_render", "FAIL", "Word PDF or page images are missing or changed"))
            for item in word["results"]:
                if item["status"] not in ("PASS", "FAIL", "MANUAL_REQUIRED"):
                    raise ValueError("Invalid Word check status")
                name = "word_" + item["id"]
                status, detail = item["status"], item["detail"]
                if status == "MANUAL_REQUIRED":
                    status, evidence = attested(name, ("PASS", "FAIL"))
                    detail = f"{detail} | {evidence}"
                checks.append(result(name, status, detail))
            expected = read_json(expectation)
            observed = {item["id"] for item in word["results"]}
            if not observed or not {key for key in ("cover", "body", "toc") if expected.get(key)}.issubset(observed):
                checks.append(result("word_layout", "FAIL", "Missing Word check results"))
            omitted = [key for key in ("cover", "body", "toc") if not expected.get(key)]
            for key in omitted:
                reason = spec.get("word_not_applicable", {}).get(key)
                checks.append(result("word_" + key, "NOT_APPLICABLE" if nonblank(reason) else "MANUAL_REQUIRED",
                                     reason or f"Specify Word {key} expectations or why they are inapplicable"))
    else:
        status, evidence = attested("word_layout", ("PASS", "FAIL"))
        checks.append(result("word_layout", status,
                             f"No Word receipt: confirm pagination and page layout by hand | {evidence}"))

    if spec["mode"] == "revision":
        scope = spec.get("scope", {})
        if scope.get("baseline") and (folder / scope["baseline"]).resolve() == docx.resolve():
            checks.append(result("scope", "FAIL", "The baseline and deliverable must be different files"))
        elif scope.get("method") == "manual" and scope.get("baseline") and nonblank(scope.get("authorization")):
            baseline = folder / scope["baseline"]
            if digest(baseline) != scope.get("baseline_sha256"):
                checks.append(result("scope", "FAIL", "The authorized baseline changed"))
            else:
                checks.append(result("scope", *attested("scope", ("PASS", "FAIL"))))
        elif not scope.get("baseline") or not scope.get("fields"):
            checks.append(result("scope", "MANUAL_REQUIRED", "Record the baseline and authorized edits"))
        else:
            changes = scope_changes(folder / scope["baseline"], docx, scope["fields"])
            checks.append(result("scope", "FAIL" if changes else "PASS", changes))
            if scope.get("baseline_word_receipt") and word and scope.get("allowed_pages"):
                baseline_receipt = folder / scope["baseline_word_receipt"]
                baseline = read_json(baseline_receipt)
                if baseline["docx_sha256"] != digest(folder / scope["baseline"]):
                    checks.append(result("scope_pages", "FAIL", "Baseline Word receipt is stale"))
                elif not rendered_files_match(baseline_receipt, baseline):
                    checks.append(result("scope_pages", "FAIL", "Baseline Word PDF or page images are missing or changed"))
                elif not all(baseline.get(key) == word.get(key) and word.get(key) is not None
                             for key in ("renderer", "dpi", "preserved_fields")):
                    checks.append(result("scope_pages", "MANUAL_REQUIRED", "Use matching Word render settings"))
                else:
                    old, new = baseline["page_sha256"], word["page_sha256"]
                    allowed = {str(page) for page in scope["allowed_pages"]}
                    changed = [page for page in (old.keys() | new.keys()) - allowed if old.get(page) != new.get(page)]
                    checks.append(result("scope_pages", "FAIL" if changed else "PASS", sorted(changed)))
            else:
                checks.append(result("scope_pages", "MANUAL_REQUIRED", "Compare the unaffected rendered pages"))

    checks.extend(facts_review(spec.get("facts", []), spec.get("no_facts"), spec.get("conflicts", []), texts, folder))
    if spec["mode"] == "new" or "requirements" in spec:
        checks.append(course_coverage(spec.get("requirements"), texts))
    for name in ("visual", "evidence", "template"):
        permitted = ("PASS", "FAIL", "NOT_APPLICABLE") if name == "template" else ("PASS", "FAIL")
        checks.append(result(name, *attested(name, permitted)))
    templates = spec.get("template_sources", {})
    if templates:
        if not all(templates.get(role, {}).get("path") and templates[role].get("sha256")
                   for role in ("course_template", "template")):
            checks.append(result("template_provenance", "MANUAL_REQUIRED", "Record original and working-template path and digest"))
        elif any(digest(folder / item["path"]) != item["sha256"] for item in templates.values()):
            checks.append(result("template_provenance", "FAIL", "A recorded template changed"))
        elif manual.get("template", {}).get("status") == "NOT_APPLICABLE":
            checks.append(result("template_provenance", "FAIL", "A supplied template requires fidelity review"))
        else:
            checks.append(result("template_provenance", "PASS", "Original and working templates match the recorded digests"))
            with ZipFile(folder / templates["course_template"]["path"]) as package:
                original = etree.fromstring(package.read("word/document.xml"))
            expected, actual = template_layout(original), template_layout(root)
            if expected != actual:
                status, detail = attested("layout_change", ("PASS", "FAIL"))
                checks.append(result("template_layout", status, {"original": expected, "output": actual, "review": detail}))
            else:
                checks.append(result("template_layout", "PASS", actual))
    elif manual.get("template", {}).get("status") == "PASS" and spec["mode"] == "new":
        checks.append(result("template_provenance", "MANUAL_REQUIRED", "Record the actual original and working templates"))
    for finding in spec.get("findings", []):
        if finding.get("severity") not in ("Critical", "Major", "Minor"):
            raise ValueError("Findings require Critical, Major or Minor severity")
        checks.append(result("finding", "FAIL", finding["detail"], finding["severity"]))
    return {**finish(checks), "docx_sha256": identity, "inputs_sha256": binding}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("acceptance", type=Path)
    parser.add_argument("--fingerprints", action="store_true", help="print hashes to bind an actual manual review")
    args = parser.parse_args()
    try:
        outcome = (fingerprints(args.acceptance, read_json(args.acceptance))
                   if args.fingerprints else review(args.acceptance))
    except (AttributeError, KeyError, ValueError, TypeError, OSError) as error:
        parser.exit(2, f"Review failed: {error}\n")
    print(json.dumps(outcome, ensure_ascii=True, indent=2))
    return 0 if args.fingerprints or outcome["status"] == "PASS" else 2


if __name__ == "__main__":
    raise SystemExit(main())
