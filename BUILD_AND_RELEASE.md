# Build and Release

This project is a PowerPoint VBA add-in. Editing files under `vba/` only changes source code in the repo. It does not update the add-in already loaded by PowerPoint.

## Required AddIns Path

Formal test and load path:

```text
C:\Users\ac018\AppData\Roaming\Microsoft\AddIns\
```

Always copy a versioned `.ppam` to this folder for PowerPoint testing. Do not overwrite a known-good build without keeping a versioned copy.

## Build Sequence

1. Choose the next version name.
2. Update only the necessary source file and 1 to 3 functions.
3. Run the active build script, currently one of:
   - `cscript //nologo .\build_new_project.vbs`
   - `cscript //nologo .\build_v8_72.vbs`
4. Patch/inject Ribbon assets with the active patch script when required:
   - `python .\patch_ppam_2006ui.py <input_raw.ppam> <output_versioned.ppam>`
5. Verify the package contains:
   - `ppt/vbaProject.bin`
   - `customUI` XML
   - `customUI` relationships if applicable
   - expected icon assets
6. Copy the final versioned PPAM to:
   - `C:\Users\ac018\AppData\Roaming\Microsoft\AddIns\`
7. Load PowerPoint and run the minimum test plan.
8. Record results in `DEV_LOG.md`.

## Version Naming

Use explicit version names that describe purpose:

- `V8_74_debug`
- `V8_75_fix_append_base_cell`
- `V8_76_guard_stale_shape_reference`

Example package names:

- `CurtainWallTool_V8_74_debug.ppam`
- `CurtainWallTool_V8_75_fix_append_base_cell.ppam`

## Release Rules

- Every VBA change requires a new package before PowerPoint testing.
- Every package used for testing must be versioned.
- Every failed test must update `DEV_LOG.md` and `CURRENT_TASK.md`.
- Do not treat `vba/*.bas` edits as deployed until the PPAM has been rebuilt, patched, copied, loaded, and smoke-tested.

