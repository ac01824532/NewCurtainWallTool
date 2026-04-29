# NewCurtainWallTool Handoff

Date: 2026-04-29
Workspace: `C:\Users\ac018\OneDrive\Desktop\NewCurtainWallTool`

## Project State

NewCurtainWallTool is a PowerPoint VBA add-in for curtain-wall drawing management. Users mark elevation drawings with region shapes such as `R_glass`, `R_alum`, `R_open`, dividers, openings, and freeform boundaries. Generate should produce material outputs and data exports from those marked shapes.

The current development priority is governance: small testable changes, clean Git history, explicit handoff notes, and repeatable package/test steps.

## Current Source Layout

- VBA source: `vba/`
- Ribbon XML: `customUI14.xml`
- Icons: `icons/`
- Build scripts: `build_new_project.vbs`, `build_v8_72.vbs`
- PPAM patch scripts: `patch_ppam.py`, `patch_ppam_2006ui.py`
- Architecture and export contract docs: `docs/adr/`, `docs/schema/`
- Existing package anchors: `artifacts/`
- Runtime/debug output: `output/`

## Completed

- Minimum new-folder project files are present.
- Governance docs have been added:
  - `CODEX_RULES.md`
  - `HANDOFF.md`
  - `DEV_LOG.md`
  - `TEST_PLAN.md`
  - `BUILD_AND_RELEASE.md`
  - `CURRENT_TASK.md`
- Git workflow is defined for small-task commits and bug-fix branches.
- No VBA main logic was modified in this governance pass.
- No PPAM was built or repackaged in this governance pass.

## Known Issues

- Active bug: `R_alum_Freeform 52` fails during Generate.
- Failure point is currently located at `AppendHybridBaseCellOutputs`.
- Latest known target debug facts:
  - `REGION_INFO` succeeds
  - `rawNodes=8`
  - `boundaryPoints=7`
  - `DIVIDERS count=13`
  - `openings=7`
  - `activeCells=46`
  - `APPEND_BASE_CELL_ERROR -2147188720 Shape (unknown member) : Object does not exist.`
  - `baseOutputCount=0`
  - `FINAL_MATERIAL_COUNT=0`

## Operational Lessons

- Do not assume a modified `.bas` file is loaded by PowerPoint. Rebuild and package the PPAM first.
- PowerPoint COM save/import can preserve VBA while missing Ribbon assets. Package verification must check both VBA and `customUI` assets.
- Multiple PPAMs in the AddIns folder can cause version confusion. Use versioned filenames and unload old test builds when needed.
- Debug logs are evidence, not source. Keep useful log summaries in `DEV_LOG.md` and `CURRENT_TASK.md`; do not rely on `output/*.txt` staying tracked.

## Next Step

Create branch `fix/append-base-cell-stale-shape`, then inspect the smallest relevant surface around `AppendHybridBaseCellOutputs`. The next fix should target stale/deleted shape references only. Do not change clipping, fallback, JSON export, or package flow as part of the first bug-fix pass.

