---
name: engineering-lab-report
description: "编写、修订或审查工科课程实验报告（DSP、嵌入式、电路、自动控制、PLC、传感器、机器人、机电等）。当用户要求写实验报告、改报告、审查报告，或需要依据实验指导书、评分表、Word 模板、源码、电路图、实测数据和照片产出带真实证据、规范图表、参考文献、Word 版式与分页核对的中文报告时使用。Prepare, revise, or audit engineering course lab reports from experiment instructions, rubrics, templates, code, schematics, measurements, and photos; use for DSP, embedded systems, circuits, controls, PLC, sensing and robotics labs."
metadata:
  version: "2.0.1"
license: MIT
---

# Engineering Lab Report

Follow the requested scope. A review is read-only. For a deliverable, revise a copy of the supplied draft or template when available. Do not edit project files, run hardware, or overwrite source evidence just to prepare a report. Use the course instructions, rubric and explicit user directions to choose headings, terminology, numbering, units, required evidence and page limits. Do not apply the DSP case's structure or page limit to another course.

## Environment

Run every script from this skill's own directory with `python` (`python -X utf8` on Windows). Required: Python 3.10+, `python-docx`, `Pillow>=10.1`, `lxml`. `matplotlib` is needed only for `draw.py plot`. The Word page check needs Microsoft Word plus a PDF rasterizer: Poppler `pdftoppm` on PATH, or PyMuPDF, which `render-word.ps1` uses automatically through `scripts/pdf_to_png.py`. The render script runs on Windows PowerShell 5.1 or PowerShell 7. When a dependency is missing, report the exact missing package and stop the affected check; never substitute a weaker verification for it.

## End-to-end workflow

A short request such as “用这个 Skill 写项目三的实验报告” selects the full new-report workflow. Treat all attached materials as inputs. Read the relevant course chapter and the template's embedded instructions before composing. For a new report, map each course requirement to its source locator and an actual passage in the report using the README's `requirements` field. An unmet measurement objective can map to a precise limitation. Request only evidence needed for an unresolved claim.

Preserve the template's section boundaries, numbering restarts, contents depth and chapter start conventions. Derive the expected layout from the original template before editing. Verify those expectations in the rendered deliverable. For an experiment documented with both implementation and observations, explain at each important stage what the implementation does, why that action matters, and which observation supports the conclusion. Use source identifiers and timestamps, sample rows or instrument traces where available. Check the full supplied implementation before declaring information missing. A figure or table should clarify a relationship the prose alone leaves hard to follow.

For each report delivered, keep the actual acceptance JSON, Word receipt and gate output in a review folder beside the deliverable. Run `python scripts/review.py acceptance.json` from this skill (resolve script paths against the installed directory). State the returned status in the handoff and identify the record. Exit 2 or an absent receipt leaves the document a draft. An explicit draft-only request can stop early with the outstanding checks named. Never create a substitute Word receipt or prefill manual PASS values. Evaluate content coverage and the meaning of cited evidence in the actual report before recording evidence review.

| Stage | Input and work | Output and check |
|---|---|---|
| 1. Inventory | Find instructions, template, rubric, active project, schematics/revisions, raw data, screenshots, and logs. Read text **and** diagrams, tables and slide notes if relevant. Record source locators and versions. | Requirements list and evidence log. Reconcile conflicts and identify material gaps. Use `templates/evidence-log.md`. |
| 2. Analyze | Trace actual entry points, control flow, timing, configuration and hardware connections. For data, inspect acquisition setup, units, sampling, and original columns. | Technical outline with source lines/sections, operating assumptions and applicable ranges. Check code comments against implementation and configuration. |
| 3. Verify evidence | Label each assertion as course specification, static analysis, theory, simulation, user-observed, or instrument-measured. Recompute and test representative and boundary cases. | Claim-to-evidence mapping. Separate test attempts and actual outcomes. Resolve conflicts before committing claims. |
| 4. Plan | Map required sections, figures, tables, equations and sources to requirements and evidence. Allocate page space only after identifying mandatory material. | Outline and figure plan. Check that every essential conclusion has evidence and every figure answers a question. |
| 5. Write | Explain method, rationale, results and limitations in the course's language. Keep variable definitions adjacent to equations. Use literal observations and reproducible calculations. | Draft with traceable claims, units, source references and visible unresolved items. |
| 6. Draw | Make reviewed specifications from sources; run the drawing tools below. Inspect exported diagrams and plots, and compare each key branch, pin or plotted series with evidence. | Diagram source plus vector/raster export as appropriate. Read labels and arrows at final page size. |
| 7. Compose | Revise a copy or build DOCX with the manifest. Preserve cover, sections and native fields as required. Insert images proportionally and keep captions with their figures/tables. | DOCX with editable text, headings, citations, tables, formulas and fields. Update references, TOC and page fields in a compatible renderer. |
| 8. Audit | Reopen the actual deliverable. Verify Word pagination, inspect the render and confirm source-to-report claims from the evidence log. Run the delivery gate against this exact DOCX. | Final DOCX and review result. Deliver as final only on PASS. |

## Required rules

- Do not fabricate data, observations, measurements, debug logs, or references. Never present theoretical or simulated results as measured. Distinguish what runs in the code from what was observed on a particular board or run.
- Ground every decision, return path, loop, exceptional branch and relevant function call in the actual control flow. Use the compiled configuration when available. Ground connections in the correct schematic, board revision and verified wiring; preserve signal direction and pin identity. Make uncertainty visible or omit unverified wiring.
- Check equation derivation, variable definitions, units, integer and rounding behavior, operating mode, boundary cases and plausible magnitude. Record assumptions, including clocks, prescalers, calibration and sensor ranges when applicable.
- Use three-line formatting for body data tables by default. Use clean, readable figures and actual evidence captures when required. Retain relevant instrument settings, axes and timestamps.
- Format numeric citation markers in the text and captions as superscript by default. Keep bibliography entry numbers on the baseline. Check source mapping and citation order, and preserve code subscripts and array indices.
- When a course template is supplied and the cover is to be filled, use its original cover. Fill the confirmed values and center each value within its own field or underline. Preserve the cover's section and existing layout. Follow any different formatting or alignment explicitly required by the course or user.
- For a missing material claim, continue drafting with known evidence, mark that claim unknown or unverified and ask for the specific missing source. Never infer measurement values, success, wiring or hardware identity from plausibility.

## Execution

- Read [production](references/production.md) for evidence, diagrams, calculations and Word generation. For a targeted DOCX revision involving tables, citation styling, pagination or covers, use [Word revisions](references/word-revisions.md). Read [DSP retrospective](references/dsp-case.md) when reusing or checking the case.
- Create a reviewed JSON diagram spec, then run `python scripts/draw.py diagram spec.json <output-stem>`. For experiment plots, use `python scripts/draw.py plot --help` with the actual CSV, series, units and evidence category. Use real screenshots or photographs for observational evidence.
- For a fresh document or one with an explicit insertion slot, adapt `templates/report.json` and run `python scripts/report.py build manifest.json report.docx`. Use `audit` to inspect a finished DOCX. Open `README.md` for dependencies and commands. For arbitrary existing DOCX, use a format-preserving edit on a copy and audit the rendered result.
- On Windows with Word, use `scripts/render-word.ps1` to paginate and export a copy for page inspection. Refresh native fields when content or pagination changes. For a local formatting edit that should leave the other pages intact, use `-PreserveFields` for a like-for-like before/after check. Review the page images before delivering. Record which renderer and which technical claims were verified.
- When a course template is present, record its path and the actual working DOCX. Declare the original as `--course-template` or `course_template`, and supply the working copy as `template`. Use a new output name. Record authorized positions before a targeted revision.
- Apply the [delivery gate](references/production.md#delivery-gate-and-rechecks). Use `review.py --fingerprints` to bind the reviewed DOCX, acceptance policy and evidence inputs. A required check pending manual review blocks formal delivery. When Word COM export cannot run on a machine, never fabricate a receipt: export and page-check the DOCX by hand in Word, then record `manual.word_layout` with the reviewer and the page-by-page result. `review.py` resolves that check from the attestation and still binds it to the reviewed DOCX and inputs.
