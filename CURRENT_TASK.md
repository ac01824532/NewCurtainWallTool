# Current Task

Only one active task is allowed in this file.

## Active Task

Fix `R_alum_Freeform 52` failing during Generate.

## Current Location

Failure has been located to `AppendHybridBaseCellOutputs`.

## Known Log

```text
REGION_INFO success
rawNodes=8
boundaryPoints=7
DIVIDERS count=13
openings=7
activeCells=46
APPEND_BASE_CELL_ERROR -2147188720 Shape (unknown member) : Object does not exist.
baseOutputCount=0
FINAL_MATERIAL_COUNT=0
```

## Current Hypothesis

An Office shape reference is stale or deleted before or during the base-cell append/opening subtraction path. The first fix should guard or re-resolve only that reference path.

## Constraints

- Do not change clipping in the first fix pass.
- Do not change fallback behavior in the first fix pass.
- Do not change JSON export in the first fix pass.
- Do not edit more than one VBA source file in the first fix pass.
- Touch at most 1 to 3 functions.
- Rebuild/package PPAM before any PowerPoint test claim.

## Next Step

Create branch `fix/append-base-cell-stale-shape`, inspect the smallest relevant code around `AppendHybridBaseCellOutputs`, then propose or make one narrow guard/re-resolve fix.

