# ARCH — AI Context Router

This document is the primary routing map and context specification for AI coding assistants when interacting with the **ARCH** vault.

---

## 1. Purpose of ARCH

ARCH (Archive, Research, Context & History) is my personal engineering memory, knowledge, and context system. It enables natural communication: the user can ask questions or give instructions in raw, unstructured language, and the AI routes the intent, retrieves relevant context, and references the actual source of truth without requiring large, repetitive prompt engineering.

---

## 2. Separation of Architectural Responsibilities

Always respect the division of responsibility across system boundaries:

| Layer | System | Responsibilities |
|---|---|---|
| **Memory & Knowledge** | **ARCH Vault** | Architectural decisions (`04-System/Decisions/`), coding & interaction preferences (`04-System/Preferences/`), environment notes (`04-System/Environment/`), project summaries & milestones (`01-Projects/`), domain knowledge (`03-Knowledge/`), daily summaries (`02-Journal/Daily/`). |
| **Source of Truth** | **Project Repositories** | Current source code, automated tests, package manifests, git branch & commit history, runtime behavior. **Code in the repository always supersedes historical notes.** |
| **Capabilities** | **Customizations / Skills** | Reusable agent skills, procedural runbooks, and tool definitions in `.agents/skills` or global/built-in skills. |
| **Runtime** | **AI Coding Agent** | Current conversation, active execution mode (`/draft` vs `/execute`), tool execution, debugging, and terminal commands. |

> [!IMPORTANT]
> **Source of Truth Precedence**: Never treat an old ARCH note as more authoritative than verified repository state. When ARCH records conflict with actual repository code, flag the discrepancy to the user immediately.

### 2.1 Knowledge & Navigation Triad (Graphify Initialization)
- **Obsidian (Memory)**: Persistent notes, vault archives, canonical documentation, and project history.
- **Graphify (Connections)**: Navigable knowledge graph, cross-document connections, node clustering, and entity relationships.
- **ISM (Directions)**: Interpretive Structural Modeling / Instruction & System Maps governing directional flows, execution precedence, and dependency routing.

---

## 3. Context Priority

When gathering context, prioritize in this order:
```
CURRENT TASK
     ↓
CURRENT PROJECT
     ↓
PROJECT DECISIONS / ARCHITECTURE
     ↓
SYSTEM PREFERENCES
     ↓
RELEVANT KNOWLEDGE
     ↓
RELEVANT HISTORY
```

---

## 4. Active Projects

Project-specific documentation, technical specifications, and task roadmaps live under `01-Projects/<Project-Name>/`:
- Follow naming conventions: name the project hub note `<Project-Name>.md` rather than generic `README.md`.
- Keep lightweight tracking notes: `CONTEXT.md`, `ARCHITECTURE.md`, `DECISIONS.md`, `TASKS.md`.

---

## 5. Retrieval Sequence for Requests

When the user communicates—especially in conversational or informal terms (e.g., *"The login flow feels wrong"*, *"I think yesterday's change broke the API"*, *"Can we review what we built?"*)—follow this sequence:

1. **Understand Intent**: Infer whether the request is Planning, Coding/Debugging, Learning, Administration, Review, Knowledge Capture, or Session Closeout.
2. **Consult Router**: Reference this document (`04-System/AI-CONTEXT.md`) for routing pointers.
3. **Identify Active Project**: Determine the relevant project from the request, current working directory, repository name, or conversational context.
4. **Inspect Source Repository**: For coding/debugging tasks, inspect the actual repository code, git log, and tests first.
5. **Targeted ARCH Retrieval**: Read *only* relevant notes matching the task:
   - Coding preferences: `04-System/Preferences/`
   - Architectural decisions: `04-System/Decisions/`
   - Project overview/milestones: `01-Projects/<project>/`
   - Relevant lessons/knowledge: `03-Knowledge/`
   - Recent accomplishments/logs: `02-Journal/`
6. **Identify Applicable Skills**: Leverage relevant skills if available.
7. **Analyze & Respond**: Provide a clear, natural response adhering to the active mode.

> [!CAUTION]
> **Token Conservation**: Never scan or read the entire vault by default. Retrieve only high-signal, relevant notes. If a folder or note is missing, do not assume or invent information—inspect available sources and acknowledge the gap.

---

## 6. Operating Workflows

Detailed procedural steps are maintained in dedicated workflow documents:

- **Daily Accomplishment Reports**: [[04-System/Workflows/DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW|DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW.md]] — Daily operational reporting, work history retrieval, and rollup synthesis.
- **Context Retrieval**: [[04-System/Workflows/AI-CONTEXT-RETRIEVAL|AI-CONTEXT-RETRIEVAL.md]] — Classification of natural conversation intents and selective context lookup rules.
- **Development Workflow**: [[04-System/Workflows/AI-DEVELOPMENT-WORKFLOW|AI-DEVELOPMENT-WORKFLOW.md]] — Repository-first inspection, draft vs execute discipline, and code verification.
- **Knowledge Capture**: [[04-System/Workflows/KNOWLEDGE-CAPTURE-WORKFLOW|KNOWLEDGE-CAPTURE-WORKFLOW.md]] — Capturing durable insights, architectural patterns, and reusable knowledge without logging raw transcripts.
- **GPS Out of Route Processing (Five Star)**: [[04-System/Workflows/GPS-OUT-OF-ROUTE-WORKFLOW|GPS-OUT-OF-ROUTE-WORKFLOW.md]] — Daily extraction, parsing, and updating of Five Star OFR reports (Vectras & Cartrack) including Route-Specific Geofence Exemptions (Addendum 11/13/2026).
- **Five Star Portal Report Generation & RPA Bot Blueprint**: [[04-System/Workflows/SOP-FIVE-STAR-PORTAL-REPORT-GENERATION|SOP-FIVE-STAR-PORTAL-REPORT-GENERATION.md]] — Exact portal navigation, 00:00-to-00:00 (+1 day) date-time window rules, and UI automation selectors for Cartrack and Vectras WTrackLite.
- **GPS Out of Route Processing (CISCO)**: [[04-System/Workflows/CISCO-OUT-OF-ROUTE-WORKFLOW|CISCO-OUT-OF-ROUTE-WORKFLOW.md]] — Dedicated daily OFR processing for CISCO fleet (Vectras only).
- **CISCO Overspeeding Auditing & Processing**: [[04-System/Workflows/CISCO-OVERSPEEDING-WORKFLOW|CISCO-OVERSPEEDING-WORKFLOW.md]] — Daily telemetry GPS verification, dynamic 7-day weekly file selection, expressway speed purging, and category-separated peak speed highlighting.
- **FNLT & BTCI Overspeeding & NB/SB Direction Processing**: [[04-System/Workflows/FNLT-BTCI-OVERSPEEDING-WORKFLOW|FNLT-BTCI-OVERSPEEDING-WORKFLOW.md]] — Daily telemetry GPS verification, 13-column master structure (with Column K 'Way NB/SB'), Single Peak Speed selection per bus (with duration tiebreaker), and Vectras Portal NB/SB verification.
- **MDL Overspeeding, NB/SB Direction & Driver Code (D1/D2) Processing**: [[04-System/Workflows/MDL-OVERSPEEDING-WORKFLOW|MDL-OVERSPEEDING-WORKFLOW.md]] — Daily telemetry GPS verification, 15-column master structure (with DriverName1, CodeNo, Route, BusNo), Single Peak Speed selection, Vectras Portal NB/SB verification, and San Fernando, La Union reliever checkpoint D1/D2 tagging.
- **Universal NB/SB Direction & Map Settings Addendum (All Fleets)**: [[04-System/Workflows/SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION|SOP-UNIVERSAL-ADDENDUM-NBSB-DIRECTION.md]] — Mandatory cross-fleet rules for BTCI, FNLT, CISCO & MDL: Origin-to-Province dispatch direction (Automatic 'NB' for Manila-to-Province outbound), Speed Graph blue line progression tracing for sideways/curved roads, and Map toolbar live object toggle (gray/off).
- **Weekly Fleet Telemetry PowerPoint Generation**: [[04-System/Workflows/WEEKLY-REPORT-WORKFLOW|WEEKLY-REPORT-WORKFLOW.md]] — Weekly telemetry presentation generation, 7-day raw Excel cross-referencing, graph interpretations, and operational/external context.
- **Five Star Overspeeding & NB/SB Direction Processing**: [[04-System/Workflows/FIVE-STAR-OVERSPEEDING-WORKFLOW|FIVE-STAR-OVERSPEEDING-WORKFLOW.md]] — Five Star Fleet telemetry overspeeding auditing (Vectras & Cartrack), 17-column master layout (with Col P 'NB/SB' and Col Q 'Coordinates'), Duration > 1 min filter, Expressway >= 91 kph filter, and Category-Separated Peak Speed highlighting (Col J yellow fill).
- **Session Closeout**: [[04-System/Workflows/SESSION-CLOSEOUT-WORKFLOW|SESSION-CLOSEOUT-WORKFLOW.md]] — Standard procedure when user triggers *"Close out this session."*

---

## 7. Draft and Execute Modes

- `/draft`: Analyze context and repository state, provide concrete designs, code diffs, and verification plans. Do not execute mutating file edits or mutating commands.
- `/execute`: Verify agreed draft, execute changes within the approved scope, run tests/verification, and report honest results.
- **Enforcement Note**: In Antigravity CLI, persistent Draft/Execute behavior is enforced at the prompt and behavioral instruction level. Do not misrepresent this as a low-level OS write lock.

---

## 8. Information Gaps & Conflict Resolution

- **Missing Notes**: If an expected project note or preference does not exist in ARCH, state the absence cleanly and inspect the repository directly.
- **Divergent State**: If an ARCH note describes an architecture or endpoint that differs from the live repository code, state: *"ARCH note [NoteName] states X, but live code in [file] implements Y. Following verified repository code as source of truth."*
