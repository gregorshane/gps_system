# Workflow: Session Closeout

This workflow governs the structured closeout process when concluding a working session with Antigravity CLI.
Its purpose is to persist **meaningful outcomes** (not transcripts) into the ARCH system.

---

## 1. Closeout Trigger

The closeout workflow is initiated when the user states:

> **"Close out this session."** (or equivalent intent such as *"Wrap up for today"*, *"Let's close out"*, or `/closeout`)

---

## 2. Closeout Procedure: Two-Phase Synthesis

To maintain vault signal quality and prevent unauthorized file pollution, session closeouts follow a mandatory two-phase procedure:

```
[User triggers Closeout]
         │
         ▼
[Phase 1: Synthesize & Propose]
  • Accomplishments (Features, bug fixes, tests)
  • Decisions Made (ADRs, architectural choices)
  • Reusable Lessons (Gotchas, workarounds)
  • Unresolved Items / Next Steps
  • Proposed Note Locations
         │
         ▼
[User Reviews & Approves Gate]
         │
         ▼
[Phase 2: Persist Approved Updates]
  • Update Daily Note in 02-Journal/Daily/YYYY-MM-DD.md
  • Update Project / Decision notes if approved
```

### Phase 1: Synthesize & Present for Review
The agent analyzes the session history and repository changes (`git status`, `git diff`) and presents a clean, bulleted summary covering:

1. **Accomplishments**: High-level deliverables completed during the session (verified features, resolved bugs, passing tests).
2. **Decisions Made**: Architectural or procedural choices agreed upon.
3. **Reusable Lessons**: Notable gotchas, workarounds, or domain discoveries worth remembering.
4. **Unresolved Issues & Next Steps**: Open questions, blockers, or items queued for the next session.
5. **Proposed Vault Updates**: Explicit list of files to create or update (e.g., `02-Journal/Daily/YYYY-MM-DD.md`, `01-Projects/<name>.md`).

> [!IMPORTANT]
> **Strict Approval Gate**: Do **NOT** write, append, or modify vault files during Phase 1. The agent must pause and present the proposed summary to the user for explicit confirmation.

### Phase 2: Execute Approved Persistence
Once the user confirms (e.g., *"Looks good"*, *"Proceed"*, or provides adjustments):

1. **Daily Note**: Update or append to `02-Journal/Daily/YYYY-MM-DD.md` with the finalized summary. (Initialize using [[02-Journal/Daily/Daily-Accomplishment-Report-Template|DAR Template]] if the note does not yet exist).
2. **Project Updates**: If milestone changes were made, update the relevant note in `01-Projects/`.
3. **Decisions / Knowledge**: If a major decision or lesson was approved, record it in `04-System/Decisions/` or `03-Knowledge/`.

---

## 3. Daily Note Deduplication Rules

When writing to a Daily Note (`YYYY-MM-DD.md`):
- **Check Before Writing**: Check if the note already exists for today.
- **Update In-Place**: If it exists, UPDATE or append to the existing note. **Never** create duplicate files (e.g., `YYYY-MM-DD-1.md` or `session-001.md`).
- **Deduplicate Accomplishments**: Check if an accomplishment is already present to avoid duplicating identical accomplishments from multiple closeouts in the same day.
- **Omit Empty Categories**: Do not leave empty headings or placeholders.

---

## 4. Preservation Anti-Patterns (What to Avoid)

- **Never write conversation transcripts**: No dumping of raw dialogue, user messages, or assistant explanations.
- **Never save intermediate tool calls**: Do not log raw command outputs or scratch files.
- **Never create speculative notes**: Check if a note already exists before creating a new one.
- **Never invent non-standard folders**: Keep all notes strictly within the established ARCH folder taxonomy.
