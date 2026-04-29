# CurtainWallTool Final Handoff

Date: 2026-04-29
Workspace checked: `C:\Users\ac018\CurtainWallTool`

## Current Position

- This folder is not a Git repository. Development history was reconstructed from file names, timestamps, existing docs, package artifacts, and Codex memory.
- Product boundary is accepted: PowerPoint Add-in is the short-term production generator; Web/Mobile is the later data platform that consumes exported unit data.
- Active source of truth is the `vba\` folder, not old PPAM/PPTM binaries.
- Current export contract is `ExportUnitsJson` / `ValidateUnits` in `vba\modUnitExport.bas`; `vba\modJsonWriter.bas` is older computed-grid JSON logic and should not be treated as the live platform export path.
- Latest verified repo package: `CurtainWallTool_V8_72_base_cell_opening_bbox_injected_2006ui.ppam` passed Ribbon verification with 44 buttons, 35 callbacks, and 23 image relationships.
- Last observed live AddIns package from debug logs: `%APPDATA%\Microsoft\AddIns\CurtainWallTool_V8_74_2006ui.ppam`; it also passed Ribbon verification, but PowerPoint was not running during this final check.
- `vba\modMain.bas` still reports runtime version `V8_73`, while current package names include V8_72 and V8_74. Normalize version naming before the next formal build.

## Fastest New-Folder Restart

Copy these first. This is the minimum set that preserves the workflow.

1. VBA source:
   - `vba\modUtils.bas`
   - `vba\modShapeReader.bas`
   - `vba\modGridCalc.bas`
   - `vba\modJsonWriter.bas`
   - `vba\modUnitExport.bas`
   - `vba\modProtect.bas`
   - `vba\modAutoTag.bas`
   - `vba\modDraw.bas`
   - `vba\modMain.bas`
   - `vba\modTest.bas`
   - `vba\frmConfig.frm`
   - `vba\frmConfig.frx`

2. Ribbon and icons:
   - `customUI14.xml`
   - `icons\*.png`
   - `generate_icons.py` only if icons need regeneration

3. Build and package scripts:
   - `build_v8_72.vbs`
   - `patch_ppam_2006ui.py`
   - `patch_ppam.py` only as older fallback/reference

4. Contract and architecture docs:
   - `docs\adr\ADR-001-powerpoint-unit-data-generator.md`
   - `docs\schema\curtain-wall-units.schema.json`
   - `PROJECT_HANDOFF.md`

5. Useful runtime/data artifacts:
   - `output\unit_json_viewer.html`
   - `sample_units_export_v8_41.json`
   - `sample_units_export_v8_41_assets\slide_001.png`
   - `sample_units_export_v8_38.json` for backward-compatibility comparison

6. Latest runnable packages to keep as anchors:
   - `CurtainWallTool_V8_72_base_cell_opening_bbox.pptm`
   - `CurtainWallTool_V8_72_base_cell_opening_bbox_injected_2006ui.ppam`
   - Optional reference: `%APPDATA%\Microsoft\AddIns\CurtainWallTool_V8_74_2006ui.ppam`

## Files You Can Leave Behind

- Old versioned builds from V5 through earlier V8 iterations, unless a specific regression needs them.
- `*_raw.ppam` files after a verified patched PPAM exists.
- Most `CWT_TEST_*`, `diag_*`, `v8_*_check.png`, and `run_v8_*` scripts, unless reproducing that exact bug.
- `__pycache__`, `extracted`, `.claude`, and old backup modules like `*.bak_*`.
- `CurtainWallTool_FeatureList.md` is currently mojibake/encoding-corrupted; do not use it as authoritative documentation until re-encoded or rewritten.
- `vba\output\opening_issue_package` is an old issue package. Keep only if you need the historical opening-cut reproduction evidence.

## Recommended Clean Folder Layout

Keep the same root-level layout because existing scripts use absolute/root assumptions.

```text
CurtainWallTool_New\
  vba\
  icons\
  docs\adr\
  docs\schema\
  output\
  sample_units_export_v8_41_assets\
  customUI14.xml
  build_v8_72.vbs
  patch_ppam_2006ui.py
  patch_ppam.py
  generate_icons.py
  sample_units_export_v8_41.json
  sample_units_export_v8_38.json
  CurtainWallTool_V8_72_base_cell_opening_bbox.pptm
  CurtainWallTool_V8_72_base_cell_opening_bbox_injected_2006ui.ppam
  PROJECT_HANDOFF.md
```

## Development History Summary

- V5: initial runnable PowerPoint add-in foundation.
- V6: SPG/exclude handling, rectangular fallback, split toggle, transparency and merge style fixes, Ribbon loading fixes.
- V7.0-V7.5: experimental draw/polygon tools, polygon point ordering, manual point sequence, smart outline work.
- V7.6: major data-contract milestone. Added real `OUT_` / `OUT_GROUP_` export path, `ExportUnitsJson`, `ValidateUnits`, ADR-001, and JSON Schema.
- V7.7-V8.36: opening/cutout experiments. Tried hard cut, masks, cell union, Office boolean operations, scanline clipping, topology components, visual cleanup, and source hiding.
- V8.37-V8.43: export/viewer and Ribbon stabilization. Added opening copy/export JSON fixes, 2006 customUI packaging, Add-ins button, background image export, line endpoint fixes, group opening fixes.
- V8.44-V8.58: dense-axis and repair-candidate phase. Added axis pruning, idempotent opening handling, repair detection, fallback strategies, and safeguards against union across openings.
- V8.59-V8.72/V8.74: topology-first and current debug phase. Added opening exclude fixes, restored topology units, base-cell opening subtract/bbox attempts, and targeted debug logs for `R_alum_Freeform 52`.

## Known Problems and Lessons

- No Git repo: version history is encoded in filenames only. Start the new folder with Git immediately.
- Packaging trap: PowerPoint COM SaveAs can preserve VBA but miss Ribbon assets. Always patch the PPAM and verify package contents.
- Ribbon namespace trap: this Office setup needs 2006 `customUI/customUI.xml` style with `image="iconId"`; 2009 `customUI14.xml` with `r:id` can fail in AddIns.
- Multiple AddIns trap: many CurtainWallTool PPAMs are present in `%APPDATA%\Microsoft\AddIns`. Multiple loaded versions can make callbacks appear to come from the wrong build.
- Shell trap: PowerShell does not support Bash heredoc syntax like `python - <<'PY'`. Use PowerShell here-strings piped to Python.
- Source trap: `modJsonWriter.bas` looks like the export path but is not the live unit export contract. Use `modUnitExport.bas` for platform handoff data.
- Schema drift: current export can include `slides` background metadata. The schema was updated in this final pass to allow that field while staying backward-compatible with older samples that do not include it.
- Hard-coded paths: debug logs and viewer output assume `%USERPROFILE%\CurtainWallTool\output`. Update these if the new folder is not `C:\Users\ac018\CurtainWallTool`.
- Office geometry instability: boolean/merge/freeform operations can delete or invalidate shape references. Prefer conservative checks, explicit re-finding by name, and package-level smoke tests.
- Current open bug: slide 5, `R_alum_Freeform 52`, still generates zero material outputs. Debug now reaches the target path; the latest log shows `APPEND_BASE_CELL_ERROR -2147188720 Shape (unknown member) : Object does not exist.`
- Do not treat material count as the first issue in the current bug. The blocker is stale/deleted shape reference during base-cell append/opening subtraction.
- Tooling note: `rg.exe` returned Access Denied in this shell. Use PowerShell `Select-String` if that persists.

## Current Debug Evidence

- `output\debug_region_scan.txt` proves `GenerateColoredGroups` is scanning slide 5 and sees `R_alum_Freeform 52` plus seven `R_open_DRAW_Rectangle_183024` shapes.
- `output\debug_R_alum_Freeform_52.txt` shows: dividers = 13, openings = 7, atom grid = 80, active cells = 46, then `APPEND_BASE_CELL_ERROR` and final material count = 0.
- `HANDOFF_MIN_DEBUG.md` is now partially stale: the scan log and target debug log do exist. Keep it only as a note about the original investigation constraint.

## Next-Step Priority

1. Create a clean Git repo from the minimum file set above.
2. Normalize version naming in source, build script, package file names, and AddIns copy.
3. Fix the `R_alum_Freeform 52` stale shape reference in `AppendHybridBaseCellOutputs` / opening subtraction path.
4. Rebuild with PowerPoint COM, patch with `patch_ppam_2006ui.py`, copy to AddIns, and verify with the Ribbon verifier.
5. Run `ExportUnitsJson` and validate against `docs\schema\curtain-wall-units.schema.json`.
6. Keep PowerPoint scoped to generation/export; do not move status tracking, inspection photos, daily reports, or analytics into VBA.

## Verification Commands

```powershell
cscript //nologo .\build_v8_72.vbs
python .\patch_ppam_2006ui.py .\CurtainWallTool_V8_72_base_cell_opening_bbox_raw.ppam .\CurtainWallTool_V8_72_base_cell_opening_bbox_2006ui.ppam
python C:\Users\ac018\.codex\skills\cwt-ribbon-packager\scripts\verify_ppam_ribbon.py .\CurtainWallTool_V8_72_base_cell_opening_bbox_2006ui.ppam
Copy-Item .\CurtainWallTool_V8_72_base_cell_opening_bbox_2006ui.ppam "$env:APPDATA\Microsoft\AddIns\CurtainWallTool_V8_72_base_cell_opening_bbox_2006ui.ppam" -Force
```

PowerPoint setting required: enable Trust access to the VBA project object model.
