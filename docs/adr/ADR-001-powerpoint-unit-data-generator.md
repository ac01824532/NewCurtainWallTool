# ADR-001: PowerPoint Add-in as Unit Data Generator

## Status
Accepted

## Context
The tool has evolved from a VBA grid splitter into a PowerPoint-based curtain wall unit modeling add-in. PowerPoint is effective for engineers who need to mark real drawings, split units, merge/split generated cells, and manually correct output. It is not a reliable foundation for CAD-like continuous drawing, mobile inspection workflows, persistent status tracking, photo capture, or reporting.

The previous Web/Fabric.js direction was strategically correct for platform data, but it failed by attempting a full editor, automation, packing, curves, status tracking, and reporting in one step.

## Decision
PowerPoint remains the short-term production tool for generating curtain wall units. Its responsibility is limited to:

- Mark source regions and dividers.
- Generate, merge, split, group, lock, and manually correct units.
- Validate generated unit quality.
- Export stable JSON/CSV/PNG coordinate data.

Web and mobile systems consume exported unit JSON and own:

- Unit status updates.
- Inspection records.
- Photos and defects.
- Daily reports.
- Progress and material analytics.

## Alternatives
1. Continue expanding the PowerPoint add-in into the full platform.
   - Pros: familiar workflow and no immediate tool switch.
   - Cons: Office APIs are unstable for geometry operations, data remains trapped in shapes, and mobile/reporting workflows become difficult to evolve.

2. Rebuild the full Web editor immediately.
   - Pros: cleaner long-term technical foundation.
   - Cons: high delivery risk and repeats the previous failure mode of building editor, automation, app, and reports together.

3. Use PowerPoint as production generator and Web/Mobile as data platform.
   - Pros: keeps the proven field workflow while creating a formal platform data contract.
   - Cons: requires maintaining export schema and validation rules.

## Consequences
This makes production cutting stable sooner and gives the future platform a clean JSON contract. The tradeoff is that PowerPoint and the platform must share a versioned schema, and geometry edits made after export need a deliberate re-export workflow.
