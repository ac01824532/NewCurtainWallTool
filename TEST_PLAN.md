# Minimum Test Plan

This is the required smoke test path for any VBA behavior change. Record results in `DEV_LOG.md` after each test pass or failure.

## Preconditions

- Close or unload older CurtainWallTool add-ins when testing a new build.
- Confirm PowerPoint has permission to access the VBA project object model if the build script needs it.
- Use a versioned PPAM filename for each test build.

## Tests

| Step | Test | Pass | Fail |
| --- | --- | --- | --- |
| 1 | Build/package add-in | Versioned `.ppam` is produced without script errors. Package contains VBA project and Ribbon/customUI assets. | Build script errors, missing `.ppam`, missing `ppt/vbaProject.bin`, or missing `customUI` assets. |
| 2 | Load PowerPoint add-in | Versioned `.ppam` is copied to `C:\Users\ac018\AppData\Roaming\Microsoft\AddIns\` and appears loaded in PowerPoint. | Add-in is absent, disabled, blocked, or an older similarly named build is loaded instead. |
| 3 | Ribbon visibility | CurtainWallTool Ribbon/tab/buttons appear after PowerPoint loads the add-in. | Ribbon is missing, icons are missing, or buttons appear from the wrong add-in version. |
| 4 | Generate callback trigger | Pressing Generate reaches the expected VBA callback and creates or updates expected debug evidence. | Button click does nothing, reports missing macro/callback, or produces no new timestamped evidence. |
| 5 | `debug_region_scan` generation | `output/debug_region_scan.txt` is created or updated and includes the target slide and top-level `R_` shapes. | File is missing, stale, or does not include the target slide/region. |
| 6 | Target region debug log | `output/debug_R_alum_Freeform_52.txt` is created or updated and includes region info, dividers, openings, and active-cell counts. | File is missing, stale, or stops before target-region instrumentation. |
| 7 | Material output generation | Generate creates expected `OUT_` or `OUT_GROUP_` material outputs for the target region. | `baseOutputCount=0`, `FINAL_MATERIAL_COUNT=0`, or visible output shapes are missing. |

## Failure Rule

If a test fails, do not broaden the fix immediately. Update `CURRENT_TASK.md` with the observed failure and the next smallest hypothesis, then make one narrow change.

