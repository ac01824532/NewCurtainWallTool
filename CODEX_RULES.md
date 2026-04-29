# Codex Working Rules

This project uses low-context development mode. Every Codex session must read only the small set of files needed for the current task and must avoid expanding scope unless the user explicitly approves it.

## Scope Limits

- Work on exactly one active task at a time.
- Modify at most one source file per implementation pass.
- Modify at most 1 to 3 functions per implementation pass.
- Do not paste complete files into chat.
- Do not paste large diffs into chat.
- Do not automatically expand a bug fix into refactors, clipping rewrites, fallback rewrites, JSON changes, or packaging changes.
- If a change requires broader edits, stop and propose a short plan before editing.

## Required Session Start

Before changing source code, check:

- `CURRENT_TASK.md`
- `HANDOFF.md`
- `DEV_LOG.md`
- `TEST_PLAN.md`
- `BUILD_AND_RELEASE.md`

For VBA work, also inspect only the target module and directly related functions.

## Required Completion Report

Every completed implementation pass must report:

- Modified file
- Modified function or functions
- Test method
- Test result
- Next step

Keep the report short. Do not include full file contents or large diffs.

## Source and Package Rules

- Editing `vba/*.bas`, `vba/*.frm`, or `vba/*.frx` does not update the PowerPoint add-in by itself.
- After any VBA change, rebuild/package the PPAM before claiming it is testable in PowerPoint.
- New PPAM outputs must use a versioned name such as `V8_74_debug` or `V8_75_fix_append_base_cell`.
- The production AddIns path is `C:\Users\ac018\AppData\Roaming\Microsoft\AddIns\`.
- Do not overwrite a known-good PPAM without keeping a versioned copy.

## Git Rules

- Commit after each small completed task.
- Create a branch before bug fixing, for example `fix/append-base-cell-stale-shape`.
- Use clear commit messages:
  - `chore: add codex workflow docs`
  - `debug: add region scan log`
  - `fix: guard stale shape reference in AppendHybridBaseCellOutputs`
- Do not rewrite or force-push remote history unless the user explicitly asks for it.

## Project Boundary

PowerPoint Add-in is the short-term production generator. Web and Mobile Platform is the mid/long-term formal system. PowerPoint should produce stable unit data and exports; it should not become the full status, reporting, analytics, or field-management platform.

