# Production and verification

## Evidence and calculations

1. Extract requirements separately from facts. Record slide, page, table, drawing revision or source line. For lecture slides, look at embedded figures and screenshots if text extraction misses the designation or polarity. For code, follow the active build, main entry, initialization and ISR/task boundaries. Resolve linked configuration and actual build artifact paths, and check comments against code.
2. Trace at least the ordinary path and each distinct boundary, disabled, timeout or error path relevant to the report. When repeated checks assign to the same variable, check whether later assignments override earlier ones. For schematic-to-code validation, map connector pin → net name → controller port/function and distinguish reference wiring from actual assembly.
3. State the operating mode before calculating. Preserve exact integer or hexadecimal values to the calculation boundary. Record unit conversions, inclusive/exclusive counts, rounding/truncation, calibration and applicability. Recompute one example independently with units and compare representative cases against code or simulation. Compare measured values only when the corresponding raw evidence and setup exist.
4. Keep theoretically expected, simulated, observed, and measured values identifiable in body text, figures and tables. Preserve raw measurements untouched. Document each filter, rescale, exclusion, averaging choice and sample count. Include uncertainty or resolution when supported. A repeated bench observation is distinct from an instrument trace with units. Status and evidence labels belong to the actual trial.

### When a demonstration video is the only sample record

- If the report needs source data and none were supplied, explicitly identify any readings transcribed from video. Record source, video timestamp, displayed time or value, unit, what is visible, and visibility/uncertainty notes. Define the observation region and sampling interval, link the original frames with timestamps, and keep only visually defensible precision.
- Keep columns such as playback time and panel timer separate. For a displayed count, enter zero only when the region is clearly visible and empty; leave the value blank with a reason when occluded. Graph time readings against the intended time axis. Use scatter for discrete counts or `--allow-missing-y` for line charts with visible gaps in missing samples. Report usable and total counts. Label simulation video plots as video-derived simulation observations in the document.
- A successful-looking sequence supports what is visible. Deriving a full cycle time requires visible and defined start and end events. Confirm a drop location, interference or another event only with suitable evidence. Use the actual model or task files for claimed I/O conditions and branch logic. In the robotics example, 19 frames were transcribed, with six obscured counts left blank. The panel timer and the number of visible workpieces were reported independently.

## Drawing and insertion

| Material | Production path | Review before insertion |
|---|---|---|
| Program flow | Trace code to a node/edge list. Use Mermaid for rapid layout or export it from the reviewed JSON. The bundled renderer produces SVG and print PNG from explicit routes. | Round terminals, rectangular actions, diamond decisions, directed arrows, distinctly labelled exits. Walk every path in order, including back edges, calls and failure handling. Move lines or nodes to prevent unintended crossings or occlusion. |
| System block diagram | Draw subsystem interfaces and signal/data/power direction as SVG using `draw.py diagram` or a vector editor. | Check subsystem boundaries and arrowheads against the design. Use separate paths or clear labels where signals differ. |
| Hardware connections | Start with schematic, connector pinout and confirmed wiring for a known board revision. Use wiring mode for an annotated connection map, or an EDA export for a full schematic. | Check net names, pin numbering/orientation, voltage domains, common reference, polarity and direction. Use an undirected connection for an electrical net unless direction is supported. Leave unconfirmed pins unresolved. |
| Data plots | Use `draw.py plot` with CSV and explicit columns, unit-bearing axes, evidence class and locator. Use a separate Python analysis script for calibration, uncertainty, fits or transformations. | Check row count, missing/non-finite values, time order, physical ranges, series labels and plotted values. Distinguish conditions, units, scales, theory/simulation/measurement in caption or legend. |
| Photos, traces and IDE evidence | Capture from the actual board, instrument or project. Crop irrelevant UI and redact details unrelated to the experiment. Preserve the original image. | Verify the tool/session/file identity, legibility, probe/channel/scale if relevant, and that cropping did not remove qualifying context. |

### Diagram JSON

- Root keys are `kind` (`flow`, `system`, `wiring`), `source`, `size` in drawing coordinates, `nodes`, and `edges`.
- Node keys are `id`, `label`, `x`, `y`, `w`, `h`, optional `shape` (`terminal`, `process`, `decision`) and `font_size`. Add an `evidence` locator to each decision. Labels support hard line breaks.
- Edge keys are `from`, `to`, optional `exit`, `enter` (north/south/east/west as `n/s/e/w`, defaults south→north), `via` coordinate list, `label`, `label_at` coordinate pair for any visible label, and optionally `arrow` or `font_size`. Wiring edges require `from_pin`, `to_pin`, `evidence`. Use via points for right-angle return paths and route around nodes. The layout is reviewed and adjustable. The script checks field completeness and bounds, while crossings and source semantics require visual and technical review.
- Save vector source and export. Reuse the SVG where the target editor supports it and fonts are available. If Mermaid CLI is available, render the generated file with `mmdc -i flow.mmd -o flow-mermaid.svg` and compare the rearranged layout with the code. Otherwise the script's SVG/PNG path gives a deterministic layout. Use white backgrounds, consistent strokes, and distinguish by shape or labels rather than shadows and decorative fills.
- At insertion width, effective PNG DPI = horizontal pixels ÷ width in inches. Generate at 300 DPI or higher at the planned print width. Use the PNG for compatibility in the builder. Keep aspect ratio, constrain to the text area, place near the first reference, and inspect final size. Prefer vector source or a tightly cropped real screenshot to enlarging low-resolution graphics.

## Word workflow

1. Use the supplied template as the formatting authority. Inspect cover tables, section breaks, numbering, heading styles, Chinese/Latin font assignments, spacing and required appendix placements. For an existing document, make surgical edits to a copy. The manifest builder supports a blank document and templates with exactly one standalone `{{REPORT_BODY}}` paragraph. For complex arbitrary DOCX edits, use the installed document skill if available.
2. Use actual heading styles, not manually decorated body text. Word fields provide dynamic TOC and page numbers. Put figure captions below images and table captions above tables unless specified otherwise. Use native SEQ/REF and bookmarks for renumbering and navigation where appropriate. Verify forward references after refresh, and test actual heading jumps as required.
3. For data tables, use distinct informative columns, stated units, consistent precision, repeated header rows and three-line borders unless instructed otherwise. Use native math for editable equations. The manifest supports simple Word math and a single stacked fraction. For aligned, numbered, or complex expressions, insert native equations in the document editor or construct reviewed OMML.
4. Preserve evidence visuals, fields and formulas during compression. Cut repeated prose, resize or crop screenshots while keeping labels, use required margins, remove unintended breaks and inspect page flow. Treat an explicit page cap as a hard check, not a universal target. Native TOC refresh can change pagination. Keep the cover and headers required by the template.
5. In the manifest, apply styling to explicit citation markers. Verify source mapping, locator and first-use order where the course requires it. For existing documents use [Word revisions](word-revisions.md) for precise formatting of citations and tables, scoped cover edits, and before/after pagination checks.
6. Render the exact deliverable using the installed document renderer or Word fallback. Refresh fields on a copy, then inspect every page at legible scale. Check layout regressions involving word wrap, equation glyphs, captions, wide tables, links, section restarts and blank pages. Audit OOXML for targets/relationships as a second check. Check required Word clicks in the target environment when possible. PDF navigation or a resolvable anchor is evidence for link structure, not proof of a specific UI click.

## Final quality review

Take a fresh pass against the rubric, code and evidence. Compare formulas and charts to independent calculations, check that result wording matches the observation method, verify required assets and terms, and inspect the final pages. If applicable, hash the input and output copies to verify preservation or identity. Provide the final report with unresolved facts and rendering or platform limits only where material to the user's decision.

## Delivery gate and rechecks

| Severity | Decision |
|---|---|
| Critical | Unreadable or corrupt deliverable, fabricated or misrepresented evidence, or unauthorized destructive change. Blocks formal delivery. |
| Major | Incorrect key fact, citation or required format, broken navigation, template or scope violation. Blocks formal delivery. |
| Minor | Local presentation issue with negligible effect on technical meaning and course requirements. Record the issue and retain it in the review result if accepted. |

Every required check is PASS, FAIL or MANUAL_REQUIRED. Use NOT_APPLICABLE with a specific reason where the requirement does not apply. Formal delivery requires closed mandatory checks and no Critical or Major FAIL. Reopen the exact deliverable and bind the reviewer records to both the DOCX and the acceptance/evidence fingerprints. Declare local evidence files used by the review. A changed acceptance policy or evidence fingerprint requires re-review. Retain the Word receipt and underlying PDF/PNG.

| Change | Recheck |
|---|---|
| Reference list, citation, or caption | Citation mapping and character formatting, affected figure/table references, field refresh and changed pages |
| Cover, layout, fields, section or body length | Cover date and fields on the expected page, section numbering, first body heading, TOC targets and displayed pages, final visual review |
| Data, code, figure, table or formula | Source/versions and counting basis, units and formula, every occurrence in visuals/labels/captions/body, affected layout |
| Any scoped revision | Structural difference against the authorized positions, unaffected rendered pages, updated file binding |

Use the [evidence log](../templates/evidence-log.md) to record source conflicts and link claims to body, captions and artifacts. A matching value in the gate's recorded observations checks transcription consistency. The reviewer checks the actual source, drawing, screenshot and rendered document to establish those observations.
