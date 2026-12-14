# CLAUDE.md: Home Energy Audit [2] (SEE8115 Assignment #1)

This file briefs a Claude session that picks up this work, whether in this repository or in another folder that holds copies of the files. Read it in full before changing anything.

## 1. What the project is

An energy and carbon audit of one student dorm room in Hong Kong, written to the EMSD building energy audit format. It is a university assignment for **SEE8115** (CityU course pack labelled SEE6115-8115), **Assignment #1, "Home Energy Audit [2]"**.

| Item | Value |
|---|---|
| Auditor | Jayash Sahu (Student ID and Instructor still blank: the student fills them in) |
| Site | Room 1003B, 10/F, Hall 13, CityU Lee Shau Kee Student Residence Village, Ma On Shan, Sha Tin District, New Territories, Hong Kong (MiC building, opened 2024) |
| Household | 2 occupants (auditor + "Roommate", never named). Washroom shared by 4. Floor kitchen allocated over 32 residents. Hall laundry. All-electric (no gas) |
| Utility | CLP Power Hong Kong. Only the room AC is metered (Octopus card top-ups) |
| Audit period | 01/01/2026 to 11/10/2026. Reference month: September 2026 |
| Window | Faces 328° (NW), single glazing, curtains, about 40 min of afternoon sun |

The assignment has three parts:
1. Complete the course's **NELC / Penn State Home Energy Audit Tool** (.xlsx).
2. Complete the **EMSD EE-EAes (V.2) executive-summary form** (.xls, relevant sections only; the CBSI and lift & escalator sections are N/A), and write an **energy audit report in the EMSD EAC 2018 format**. The report covers the executive summary, objective and scope, equipment operating characteristics, at least 5 EMOs with savings and cost-benefit, historical consumption, and photos.
3. **Scale up to Sha Tin District** per m² and per capita. Compare the two, and propose a composite factor linking energy, floor area and residents.

Reference documents in the repo root (course originals, never modify): `EAC_2018.pdf`, `Guidelines to Account for and Report on GHG for Buildings in Hong Kong_English_2010.pdf`, `1_SEE6115-8115_Home Energy Audit Tool.xlsx`, `2_EE-EAes2018 (V.0)_SEE6115-8115.xls`.

**Status: complete.** All deliverables are built, checked and pushed. Later work is likely to be small edits, rewording, or a rebuild after an input changes.

## 2. File map

```
audit-inputs/QUESTIONNAIRE.md     the auditor's own answers (primary evidence, cited as S29)
audit-inputs/PHOTO_CHECKLIST.md   photo list and naming convention
photos/                           26 .jpg evidence photos + README.md index (01_room_overview ... 09i_fridge_energy_label)
deliverables/
  Home_Energy_Carbon_Audit_Report.docx / .pdf             the report (63 pages, A4)
  1_SEE6115-8115_Home Energy Audit Tool_COMPLETED.xlsx    Part 1 form
  2_EE-EAes2018 (V.0)_SEE6115-8115_COMPLETED.xls          Part 2 form (macro-enabled)
  Home_Energy_Carbon_Audit_Workbook.xlsx                  calculation workbook (16 sheets, 1,452 formulas)
  figures/fig01..fig15 .png                               report charts
scripts/                          the build pipeline (section 4)
build/                            git-ignored; holds report_data.json
```

## 3. Data flow (single source of truth)

`scripts/audit_inputs.py` holds every input: `AUDIT` metadata, `SOURCES` S1-S39 (citations with URLs) and `INPUTS` (124 rows of id, group, label, value, unit, basis, source, note). The basis is one of: Nameplate / label, Reported, Published, Derived, Assumed. Assumed values are flagged yellow in the workbook and listed in the report.

```
audit_inputs.py -> build_workbook.py -> (LibreOffice recalc) -> verify_workbook.py (vs model_check.py)
                                     -> fill_home_audit_tool.py   -> Tool_COMPLETED.xlsx
                                     -> fill_eeaes_form.py        -> EE-EAes_COMPLETED.xls   (reads sheet EE-EAes_Form_Entries)
                                     -> make_report_assets.py     -> figures/ + build/report_data.json
                                                                  -> build_report.js (+ report_helpers.js) -> .docx
                                                                  -> finalize_report.py -> TOC page numbers + .pdf
```

Every number in the report comes from the recalculated workbook through `report_data.json`. **Never type a result into the report text by hand.** Change the input in `audit_inputs.py`, then rebuild.

## 4. Rebuild commands (run from the repo root)

```bash
pip install openpyxl matplotlib xlrd   # if missing; node needs the `docx` npm package; LibreOffice + poppler-utils needed
python3 scripts/build_workbook.py deliverables/Home_Energy_Carbon_Audit_Workbook.xlsx
# recalculate so cached values exist: the xlsx skill's scripts/recalc.py <file> (LibreOffice), or open+save in Excel
python3 scripts/verify_workbook.py deliverables/Home_Energy_Carbon_Audit_Workbook.xlsx            # expect 130 checks, 0 mismatches
python3 scripts/fill_home_audit_tool.py "1_SEE6115-8115_Home Energy Audit Tool.xlsx" "deliverables/1_SEE6115-8115_Home Energy Audit Tool_COMPLETED.xlsx"
python3 scripts/fill_eeaes_form.py "2_EE-EAes2018 (V.0)_SEE6115-8115.xls" deliverables/Home_Energy_Carbon_Audit_Workbook.xlsx "deliverables/2_EE-EAes2018 (V.0)_SEE6115-8115_COMPLETED.xls"
python3 scripts/make_report_assets.py deliverables/Home_Energy_Carbon_Audit_Workbook.xlsx deliverables/figures build/report_data.json
node scripts/build_report.js build/report_data.json deliverables/figures photos deliverables/Home_Energy_Carbon_Audit_Report.docx
python3 scripts/finalize_report.py deliverables/Home_Energy_Carbon_Audit_Report.docx deliverables/Home_Energy_Carbon_Audit_Report.pdf
```

Expected outputs on a clean rebuild:
- Workbook: 159 defined names, 0 formula errors.
- Tool: 229 cells, 78 tick-box operations, 15 text boxes.
- EE-EAes: 126 edits; EMO categories I/II/III = 7/3/2.
- Assets: 15 figures.
- Report: 72 TOC entries, 63 pages.

Validate the docx with the docx skill's `validate.py`, then render pages (`pdftoppm`) and look at any page you changed.

## 5. Gotchas that break things

- **NELC Tool .xlsx: never re-save with openpyxl.** It would drop the navigation shapes, images and x14 drop-down validations. `fill_home_audit_tool.py` edits the sheet XML of a copy directly:
  - cell values;
  - tick-boxes (`ctrlProps` `checked="Checked"` plus VML `<x:Checked>`);
  - DrawingML text boxes.

  Every other part is copied byte for byte. Survey: 68 tick-boxes ticked and 15 answer boxes. NELC Questionnaire V1: 9 tick-boxes.
- **EE-EAes .xls: never re-save with any library or LibreOffice.** It is a macro-enabled BIFF8 file whose VBA hides the sheets on save and shows them on open. A user must open it in Excel **with macros enabled**, otherwise the sheets look missing. `xls_patch.py` and `biff.py` patch individual cell records inside the compound file, which keeps the VBA project, controls and sheet states intact.
  - Part 1 tick-boxes are addressed by drawing-object id: `OBJ_TICKS` = Part 1(A) "No" → 124; Part 1(B)(I) "Non-curtain wall" → 35; "Not applicable" → 12.
  - Part 3 tick-boxes are linked to cells in columns P..W = Cat I, II, III, LG, EL, AC, LE, Others. For example, row 9 is `[1,0,0,0,0,1,0,0]`.
  - The script also rewrites the cached results of the form's own formulas: Part 2 E8/E11, and Part 3 P7:W7, H2/I2/K2 and H4:L4.
  - Read it back with `xlrd` to check.
- **docx-js tables:** the A4 text width is 9412 DXA (`TEXT_W` in `report_helpers.js`). Column widths of every table must sum to 9412, and every cell needs its width too. Use `ShadingType.CLEAR`.
- **TOC:** docx-js writes an empty TOC field. `finalize_report.py` renders the document with LibreOffice and writes the page numbers into the field's cached result. Run it after every report build. In Word, the user can right-click the TOC and choose Update Field.
- `P()` in `report_helpers.js` splits multi-line text on "\n". Lines that start with "- " become bullets. A line directly before a bullet gets keepNext, so a lead-in line never orphans from its list.
- Chapter and table numbering in `build_report.js` is hard-coded. If you add a section or table, renumber the cross-references by hand (for example "Table 5.2", "section 6.3").
- Findings F1-F13 (chapter 8) map onto the 21 EMOs. Keep that mapping and the 11.3 memo list ("F1, F3-F5, F7, F9 and F10") in step if EMOs change.

## 6. Method and key assumptions

**Standards:**
- **EMSD EAC 2018:** audit steps §7.2-7.7, report contents §8.1(a)-(m), EMO categories §6.2: I = no/low cost, II = some investment, III = major investment.
- **EPD/EMSD GHG Guidelines 2010:** Scopes 1-3, reporting both the CLP factor and the territory default.

**Tariff and emission factors:**
- **Tariff:** CLP 2026 average net tariff of HK$1.406/kWh, used to turn Octopus AC spend into kWh. CityU's own AC rate is not published. Sensitivity runs use HK$1.20 (CUHK) and HK$2.31 (HKU).
- **AC spend:** HK$140/month in hot months (May-Oct) and HK$50/month in cool months (Nov-Apr) for both occupants. The stated HK$120/month average is the upper-bound scenario.
- **Emission factors:** CLP 2025 factor of 0.34 kg CO2e/kWh, plus the territory default of 0.7 kg/kWh (both reported).

**Allocation and appliances:**
- **Allocation:** the room is split 1/2 per person (household = 2). The washroom is split 2/4 and the kitchen 2/32 to the household.
- **AC:** Midea MW-12CRF8E window unit (1.5 HP, R32, inverter): 1.192 kW input, 3.34 kW cooling, CSPF 4.66, label 362 kWh/yr at 1,200 h. The set-point is 25 °C. A +1 °C rise saves 3% (HK Government figure).

**Cost-benefit:**
- Discount rate r = 4% and degradation d = 1%/yr.
- NPV = S·(1-((1-d)/(1+r))^L)/(r+d) - C.
- Also reported: simple payback, SIR, and the cost of saved energy (CSE).

**Sha Tin scale-up:**
- Inputs: 687,300 residents, 248,200 households, and floor area of 10,996,800 m² (alternative 10,104,023 m²).
- Methods: per capita, per m², per household, and the composite **E = a·A + b·N** with a = 61.8 kWh/m² and b = 829 kWh/person.

## 7. Key results (typical 12-month year)

| Indicator | Result |
|---|---|
| Household electricity (room + shares of washroom, kitchen, laundry) | 2,586 kWh/yr (1,293 per person); 52.8% used in shared facilities |
| Room 1003B | 1,219.6 kWh/yr; EUI 292.7 MJ/m² (81.3 kWh/m²) |
| Room AC | 811 kWh/yr top-down from spend vs 884 bottom-up from the label (+9.1%) |
| History since move-in (Jan-Sep 2026) | 1,956 kWh; HK$900 of AC top-ups |
| GHG | 939 kg CO2e/yr (CLP 0.34); 1,870 kg (default 0.7) |
| EMOs | 21 in total (10 Cat I, 7 Cat II, 4 Cat III). Cat I saves 660 kWh/yr (25.5%) and 224 kg CO2e |
| Hall-level Cat II (EMO-11 to EMO-15) | 1,381 kWh/yr at facility level; paybacks of 0.6-3.2 yr, all NPV positive |
| Sha Tin scale-up | Per capita 889 GWh/yr; per m² 1,896 GWh/yr (ratio 2.13 = 16.0 vs 7.5 m² per person); per household 642 GWh/yr |
| Composite factor | 1,250 GWh/yr (1,195 on the alternative area; 1,087 gas-adjusted). Benchmarks: EMSD-based 1,222 GWh/yr, CLP-based 978 GWh/yr |
| EE-EAes form | Part 3 EMO slots filled 7 Cat I / 3 Cat II / 2 Cat III. One slot shows a negative NPV (-HK$6,626), which is correct |

## 8. Writing rules for the submitted files

The deliverables were edited to read as the student's own work. Keep them that way.
- Never mention scripts, Python, code, repositories, GitHub, file paths, "live formulas", AI, or how the files were generated. The NELC tool's "Project Link" (Main Page L18) is "N/A" on purpose. Do not link the repo anywhere in the deliverables.
- No notes to the reader such as "update this field" or "review before submitting". No "how this report answers the assignment" tables. No slogans, bold catch-phrases, "key insight" boxes or arrow characters (→). Use a plain hyphen "-", not "−", and "cp", not "cₚ".
- Use plain, specific, third-person technical prose in the body. Section 13.2 is a first-person reflection with 8 plain numbered points.
- Use British spelling, HK$ and kWh. Cite EAC clauses as "EAC §x.y.z".
- Document metadata: creator and lastModifiedBy are "Jayash Sahu". Never put the student's email address in any file or commit.

## 9. Still open for the student (not for Claude unless asked)

1. Enter **Student ID** and **Instructor** on the report cover (and in `AUDIT` in `audit_inputs.py` if rebuilding).
2. Review the **Survey** sheet's opinion answers in the NELC tool (plans to move, 1-10 ratings). They are best estimates from the questionnaire.
3. Check the Sha Tin population and household figures against the C&SD and Housing Authority tables (references [33]-[39]). The 687,300 figure comes from a single source.
4. Open and save both Excel files in Excel, and the report in Word. This updates the "last saved by" fields: the course originals still carry the course staff's name and 2023/2025 dates. Then update the TOC and re-export the PDF from Word. The current PDF was produced by LibreOffice.
5. Read the report through and put any passages into their own words where the course requires it. If the course asks students to declare AI assistance, that still applies.

## 10. Repo and git

- GitHub: `jayashsahu2002-dev/Daily-Carbon-Audit-`. The working branch is `claude/awesome-dirac-r5i75g`.
- Commits so far:
  - c167b00: report, workbook and photos;
  - 2f02097: both course forms, EMSD-format report and Sha Tin scale-up;
  - 645b87f: removed tooling notes and formulaic wording.
- Do not open a pull request unless asked. Do not commit `build/`.
