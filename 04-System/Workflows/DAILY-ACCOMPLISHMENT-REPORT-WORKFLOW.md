# Workflow: Daily Accomplishment Reports (DAR)

This workflow defines the operational standards for creating, maintaining, and querying Daily Accomplishment Reports (DAR) within the ARCH vault.

---

## 1. Purpose & Core Principles

The Daily Accomplishment Report is the single source of truth for day-to-day work, engineering tasks, technical learning, and unresolved issues. It serves three main functions:
1. **Daily Operational Journaling**: Tracks what actually occurred during each work session.
2. **AI-Assisted Retrospective & Rollups**: Enables the AI assistant to quickly answer questions about past work, weekly summaries, and skill progression without reading the entire vault.
3. **Engineering Evidence**: Provides durable, verified documentation for performance evaluations, project updates, and resume building.

---

## 2. Note Naming & Location Conventions

- **Directory**: `02-Journal/Daily/`
- **Naming Format**: `YYYY-MM-DD.md` (ISO 8601 standard)
- **Template**: [[02-Journal/Daily/Daily-Accomplishment-Report-Template|Daily-Accomplishment-Report-Template.md]]
- **Constraint**: Do not create speculative or empty daily notes in advance. Only create notes for active, confirmed working days.

---

## 3. Daily Workflow (Step-by-Step)

```
[Start of Session] ──► Create/Open YYYY-MM-DD.md from Template
                             │
[During Session]   ──► Log Tasks Performed & Issues as they occur
                             │
[End of Session]   ──► Fill Accomplishments, Skills Gained & Pending Tasks
                             │
[Closeout]         ──► Review & Write End-of-Day Summary
                             │
[Promotion]        ──► Promote generic insights to 03-Knowledge/ (optional)
```

1. **Initialize Note**: Create `02-Journal/Daily/YYYY-MM-DD.md` using the template. Fill in Date, Role / Project, and Focus Area.
2. **Log Tasks Factual and Concise**: Record meaningful tasks under Section 2 with clear Purpose, Actions Taken, and Result/Status (`Completed`, `In Progress`, or `Blocked`).
3. **Capture Technical Learning**: Record newly acquired knowledge, tool features, or command syntax in Section 3 ("Technical Knowledge & Insights").
4. **Document Incidents & Blockers**: If an error, tool failure, or blocker arose, log the troubleshooting performed and current state in Section 4.
5. **Note Handover & Pending Items**: Record what needs attention on the next working day in Section 5.
6. **Reference Supporting Material**: Link relevant project notes (`[[01-Projects/...]]`) or technical logs (`[[02-Journal/Logs/...]]`).
7. **End-of-Day Review**: Draft a 2-3 sentence executive summary of the day.
8. **Knowledge Promotion**: If a non-obvious, broadly reusable technical solution was discovered, promote it to [[03-Knowledge/]] (e.g. `03-Knowledge/Programming/` or `03-Knowledge/Linux/`).

---

## 4. Information Separation Matrix

| Detail Type | Target Destination | Why |
|---|---|---|
| **Daily Activity & Task Status** | `02-Journal/Daily/YYYY-MM-DD.md` | Date-specific record of what was completed today. |
| **Verbose Diagnostics & Raw Logs** | `02-Journal/Logs/` | Long terminal dumps, benchmark outputs, and raw error traces clutter daily notes; link them instead. |
| **Broadly Reusable Solutions** | `03-Knowledge/` | Generic scripts, patterns, and OS troubleshooting applicable across multiple projects. |
| **Project Milestones** | `01-Projects/<Project>/` | High-level roadmap tracking and project architecture. |

---

## 5. AI Retrieval & Query Guidelines

### A. Query Mapping
- *"What did I accomplish today?"* → Read today's note in `02-Journal/Daily/YYYY-MM-DD.md` (Section 1 and End-of-Day Summary).
- *"What did I work on this week?"* → Read Monday–Friday daily notes for the active week in `02-Journal/Daily/`. Consolidate repeated tasks and summarize high-level outcomes.
- *"Which issues remain unresolved?"* → Check Section 4 ("Issues Encountered" where status != Resolved) and Section 5 ("Pending Tasks") in recent daily notes.
- *"What technical skills have I learned recently?"* → Review Section 3 ("Technical Knowledge & Insights") across daily notes.

### B. Agent Verification & Reporting Rules
- **Strict Evidence Standard**: Only claim work that is documented in verified notes. Never fabricate tasks, commit IDs, or hours.
- **Status Distinction**: Clearly distinguish between tasks marked `Completed` versus those marked `In Progress` or `Blocked`.
- **Source Citation**: Always cite source dates (e.g., `[[02-Journal/Daily/YYYY-MM-DD]]`) when presenting answers.
- **No Conversation Dumping**: Never paste entire chat histories into daily notes. Keep records concise, outcome-oriented, and structured.

---

## 6. Privacy & Security Safeguards
1. **Zero Secret Storage**: Never store passwords, API keys, credentials, or tokens in DAR notes.
2. **Professional Tone**: Keep descriptions objective, clear, and focused on actions, technical diagnostics, and results.
