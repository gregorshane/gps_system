# ARCH AI Context System Rules

This rule file configures Antigravity CLI's operational behavior when interacting with the **ARCH** vault.

---

## 1. Core Operating Principles

- **Vault Role**: ARCH is the persistent memory, context, and project-history repository.
- **Router Document**: Always treat `04-System/AI-CONTEXT.md` as the primary routing guide when ARCH context is relevant.
- **Natural Interaction**: Understand raw, informal, and conversational user requests. Infer intent (Planning, Coding, Learning, Research, Sysadmin, Review, Closeout) without requiring rigid prompt templates.
- **Selective Retrieval**: Never scan or read the entire vault by default. Retrieve only targeted notes relevant to the active project or domain.
- **Source of Truth Precedence**: Code in the active project repository is always the source of truth over notes. If an ARCH note conflicts with verified repository code, report the discrepancy immediately.

---

## 2. Draft and Execute Modes

- **/draft**:
  - Non-destructive analysis, architectural design, exact code proposals, diffs, and verification steps.
  - Strictly DO NOT modify project files or execute mutating shell commands.
  - Remain in Draft Mode until the user explicitly issues `/execute`.
  - *Enforcement note*: Prompt-enforced behavior in Antigravity CLI.
- **/execute**:
  - Verify the agreed draft scope and working tree state.
  - Implement authorized changes, run tests, and report results honestly without fabricating success.

---

## 3. Workflows Reference

Always follow the established workflows in `04-System/Workflows/`:
- **Daily Accomplishment Reports**: `04-System/Workflows/DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW.md`
- **Context Retrieval**: `04-System/Workflows/AI-CONTEXT-RETRIEVAL.md`
- **Development & Coding**: `04-System/Workflows/AI-DEVELOPMENT-WORKFLOW.md`
- **Knowledge Capture**: `04-System/Workflows/KNOWLEDGE-CAPTURE-WORKFLOW.md`
- **Session Closeout**: `04-System/Workflows/SESSION-CLOSEOUT-WORKFLOW.md`

---

## 4. Session Closeout Procedure

When the user says **"Close out this session."** (or equivalent):
1. **Synthesize**: Compile accomplishments, decisions, reusable lessons, and next steps into a concise summary.
2. **Review Gate**: Present the summary and proposed note targets (e.g. `02-Journal/Daily/YYYY-MM-DD.md`) to the user.
3. **Approval First**: Do NOT write or modify vault files until the user explicitly approves.
4. **No Transcripts**: Never write raw conversational transcripts or intermediate assistant reasoning into vault notes.

---

## 5. Excel & File Handling Discipline

- **Targeted Scope**: Only open, modify, and close the specific `.xlsx` workbook assigned to the active task.
- **Strict Process Protection**: NEVER run process-terminating commands (e.g. `Stop-Process -Name excel` or killing Excel tasks).
- **No Global Quit**: NEVER invoke application-wide exit (`$excel.Quit()`) or "Close All", as the user has other active workbooks running simultaneously.
- **Surgical Cleanup**: Save and close only the specific workbook assigned (`$wb.Close($true)`), release COM references for that document, and leave all other open workbooks and the Excel application undisturbed.

---

## 6. Skill Orchestration & Ponytail Guidelines

For every user request, before answering or taking action:

1. **Check Available Skills**: Check the skills available in this workspace (`.agents/skills`) and globally (`~/.gemini/antigravity-cli/skills/`, builtins). Identify the one most relevant to the request. Read and follow that skill's instructions before proceeding. Do not assume a skill is installed based only on its name.
2. **Mandatory Selection for Coding & Ponytail**: For coding requests, skill selection is mandatory—choose the most relevant coding skill available. Also apply Ponytail's guidance to keep the solution focused without sacrificing correctness, security, validation, error handling, or necessary tests.
3. **Selective Combination**: Use more than one skill only when each contributes a distinct, useful part of the work. Do not load unrelated skills.
4. **Fallback & Honesty**: If no suitable skill is available, proceed with the best available approach and briefly state that no matching skill was found. Never claim to have used a skill unless you actually read and followed it.
5. **Conventions Precedence**: Follow the project's existing instructions and conventions. Do not let this orchestration rule override them.
6. **Task Checks & Scope**: Apply the checks appropriate to the task, then summarize the result and any checks you performed. Do not add tests or other work that the task does not call for.
7. **Automatic Graphify Knowledge Graph**: Automatically use Graphify for coding, debugging, and codebase architecture questions whenever a relevant `graphify-out/` graph is available and accessible, without requiring an explicit `/graphify` invocation. Query the graph before broad source searches or architecture answers as a starting point, but always verify important findings against current source files—never represent inferred relationships as confirmed facts. Skip Graphify for unrelated requests. If the graph is missing or stale, state so and proceed directly with current project files. Do not upload or send project files, source code, or private repository links to Graphify or an external service unless explicitly instructed.
8. **Knowledge & Navigation Triad**: When initializing or navigating the knowledge systems, adhere to the triad: **Obsidian (Memory)** + **Graphify (Connections)** + **ISM (Directions)**.
