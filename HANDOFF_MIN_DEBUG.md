\# CurtainWallTool Minimal Debug Handoff



\## Current Status

We are debugging a PowerPoint VBA add-in called CurtainWallTool.



The target issue is NOT version loading anymore.

The user has confirmed PowerPoint is loading the latest add-in.



\## Target

PPT: test\_Elevation.pptx

Slide: 5

Shape: R\_alum\_Freeform 52



\## Symptom

Generate is expected to create:

C:\\Users\\ac018\\CurtainWallTool\\output\\debug\_R\_alum\_Freeform\_52.txt



But after pressing Generate, this file is not created.



\## Important Rule

Do not debug clipping/material count yet.

First determine why debug instrumentation does not trigger.



\## Existing Work

Debug instrumentation was added to:

vba/modMain.bas



Known helper/function names may include:

\- GenerateColoredGroups

\- IsDebugTargetRegion

\- DebugTargetLog

\- ResetDebugTargetLog

\- BuildRegionInfoFromShape

\- SliceRegionHybrid

\- AppendHybridBaseCellOutputs



\## Next Task

Add the smallest possible scan log at the earliest safe entry point of GenerateColoredGroups.



The scan log must be independent of IsDebugTargetRegion.



Output:

C:\\Users\\ac018\\CurtainWallTool\\output\\debug\_region\_scan.txt



The scan log should record:

\- timestamp

\- slide index

\- all top-level shape names beginning with R\_

\- shape type

\- left/top/width/height



\## Constraints

\- Modify only vba/modMain.bas

\- Modify at most 1 existing function

\- Add at most 1 small helper if necessary

\- Do not change Generate logic

\- Do not change clipping

\- Do not change fallback

\- Do not change JSON export

\- Do not paste full diff

\- Keep response under 15 lines

