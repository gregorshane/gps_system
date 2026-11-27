# ARCH Vault Initialization Prompt

This document provides a clean, self-contained, production-ready prompt to initialize a fresh **ARCH** vault on any workstation (Fedora, Ubuntu, macOS, or Windows) using an AI coding assistant (such as Google Antigravity CLI, Claude Code, or Cursor).

> [!NOTE]
> This template reflects our **latest production ARCH architecture**:
> - **Knowledge & Navigation Triad**: Obsidian (Memory) + Graphify (Connections) + ISM (Directions)
> - **Antigravity CLI & Ponytail**: Skill orchestration, minimal code bloat, surgical development discipline, and persistent Draft/Execute operational modes
> - **Sanitized for Generalist Usage**: Completely free of personal records, employer details, or private project code. All On-the-Job Training (OJT) directories and materials (`05-OJT/`, `OJT-HOME.md`) have been omitted.

---

## ⚡ Quick Option: Terminal Scaffolding First

If you prefer to scaffold the directory structure in your terminal before running the AI prompt:

### Linux / macOS (Bash / Zsh)
```bash
mkdir -p 00-Inbox 01-Projects 02-Journal/{Daily,Logs} \
         03-Knowledge/{AI,Programming,Linux,Windows,General} \
         04-System/{Decisions,Environment,Preferences,Workflows} \
         99-Archive

touch 00-Inbox/.gitkeep 01-Projects/.gitkeep 02-Journal/Logs/.gitkeep \
      04-System/Decisions/.gitkeep 99-Archive/.gitkeep
```

### Windows (PowerShell)
```powershell
New-Item -ItemType Directory -Force -Path `
  "00-Inbox", "01-Projects", "02-Journal/Daily", "02-Journal/Logs", `
  "03-Knowledge/AI", "03-Knowledge/Programming", "03-Knowledge/Linux", "03-Knowledge/Windows", "03-Knowledge/General", `
  "04-System/Decisions", "04-System/Environment", "04-System/Preferences", "04-System/Workflows", `
  "99-Archive" | Out-Null

"", "", "", "", "" | ForEach-Object {
  New-Item -ItemType File -Force -Path "00-Inbox/.gitkeep", "01-Projects/.gitkeep", "02-Journal/Logs/.gitkeep", "04-System/Decisions/.gitkeep", "99-Archive/.gitkeep"
}
```

---

## 🤖 Master AI Agent Prompt

Copy and paste the entire block below into your AI assistant session in the target vault folder:

```markdown
You are an expert systems and knowledge architect. Initialize a clean, robust personal engineering and AI-context vault named "ARCH" (Archive, Research, Context & History) in the current working directory.

This vault acts as persistent external memory, workflow orchestration layer, and project context hub for Obsidian and AI coding assistants (such as Google Antigravity CLI). It adheres to the Knowledge & Navigation Triad:
- **Obsidian (Memory)**: Persistent notes, vault archives, canonical documentation, and project history.
- **Graphify (Connections)**: Navigable knowledge graph, cross-document connections, node clustering, and entity relationships.
- **ISM (Directions)**: Interpretive Structural Modeling / Instruction & System Maps governing directional flows, execution precedence, and dependency routing.

Do NOT populate personal data, employer details, or real project secrets. This vault is configured for generalist software engineering and research usage. Scaffold the exact taxonomy, system router, preferences, workflows, rule files, and templates described below.

---

### Step 1: Create Directory Taxonomy

Create the following folder hierarchy (adding `.gitkeep` in empty terminal folders):

- `00-Inbox/`
- `01-Projects/`
- `02-Journal/Daily/`
- `02-Journal/Logs/`
- `03-Knowledge/AI/`
- `03-Knowledge/Programming/`
- `03-Knowledge/Linux/`
- `03-Knowledge/Windows/`
- `03-Knowledge/General/`
- `04-System/Decisions/`
- `04-System/Environment/`
- `04-System/Preferences/`
- `04-System/Workflows/`
- `99-Archive/`

---

### Step 2: Create Core System & Rule Files

#### 1. `.gitignore`
```gitignore
# Obsidian ephemeral UI & layout cache
.obsidian/workspace.json
.obsidian/workspace-mobile.json
.obsidian/graph.json
.obsidian/cache/
.obsidian/plugins/*/data.json.bak

# OS generated files
.DS_Store
Thumbs.db

# Graphify ephemeral AST cache (preserves reports and visualizations)
graphify-out/cache/

# Local AI assistant scratchpads & temporary logs
*.tmp
*.log
```

#### 2. `GEMINI.md` (Workspace Instruction & Safety Rules)
```markdown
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

## 5. Skill Orchestration & Ponytail Guidelines

For every user request, before answering or taking action:

1. **Check Available Skills**: Check the skills available in this workspace and identify the one most relevant to the request. Read and follow that skill's instructions before proceeding. Do not assume a skill is installed based only on its name.
2. **Mandatory Selection for Coding & Ponytail**: For coding requests, skill selection is mandatory—choose the most relevant coding skill available. Also apply Ponytail's guidance to keep the solution focused without sacrificing correctness, security, validation, error handling, or necessary tests.
3. **Selective Combination**: Use more than one skill only when each contributes a distinct, useful part of the work. Do not load unrelated skills.
4. **Fallback & Honesty**: If no suitable skill is available, proceed with the best available approach and briefly state that no matching skill was found. Never claim to have used a skill unless you actually read and followed it.
5. **Conventions Precedence**: Follow the project's existing instructions and conventions. Do not let this orchestration rule override them.
6. **Task Checks & Scope**: Apply the checks appropriate to the task, then summarize the result and any checks you performed. Do not add tests or other work that the task does not call for.
7. **Automatic Graphify Knowledge Graph**: Automatically use Graphify for coding, debugging, and codebase architecture questions whenever a relevant `graphify-out/` graph is available and accessible, without requiring an explicit `/graphify` invocation. Query the graph before broad source searches or architecture answers as a starting point, but always verify important findings against current source files—never represent inferred relationships as confirmed facts. Skip Graphify for unrelated requests. If the graph is missing or stale, state so and proceed directly with current project files. Do not upload or send project files, source code, or private repository links to Graphify or an external service unless explicitly instructed.
8. **Knowledge & Navigation Triad**: When initializing or navigating the knowledge systems, adhere to the triad: **Obsidian (Memory)** + **Graphify (Connections)** + **ISM (Directions)**.
```

#### 3. `HOME.md` (Vault Dashboard Hub)
```markdown
# ARCH — Home Dashboard

Welcome to **ARCH**, your persistent knowledge base, context engine, and project tracking vault.

---

## 🧭 Vault Navigation

- **[[00-Inbox/]]**: Rapid notes capture, temporary memos, and unsorted inputs.
- **[[01-Projects/]]**: Active and tracking projects, system overviews, milestones, and technical notes.
  - *(Add active projects here, e.g. [[01-Projects/Sample-Project/Sample-Project|Sample Project]])*
- **[[02-Journal/]]**:
  - `Daily/`: Daily notes & [[02-Journal/Daily/Daily-Accomplishment-Report-Template|DAR Template]].
  - `Logs/`: Chronological logs and operational event records.
  - Workflow: [[04-System/Workflows/DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW|Daily Accomplishment Report Workflow]].
- **[[03-Knowledge/]]**: Reusable domain knowledge and technical reference:
  - `AI/`: Agent architectures, prompts, model capabilities, and workflows.
  - `Programming/`: Patterns, language notes, idioms, and code snippets.
  - `Linux/` & `Windows/`: OS administration, shell scripts, CLI tips, and environment guides.
  - `General/`: Concepts, methodologies, and cross-cutting notes.
- **[[04-System/]]**: ARCH AI system configurations, workflows, and preferences:
  - [[04-System/AI-CONTEXT|AI Context Router (`AI-CONTEXT.md`)]]
  - [[04-System/Preferences|Global Preferences (`Preferences.md`)]]
  - `Workflows/`: Standard procedures for AI context retrieval, development, and closeouts.
  - `Preferences/`: Interaction styles, coding standards, and agent rules ([[04-System/Preferences/USER-PREFERENCES|User Preferences]], [[04-System/Preferences/OBSIDIAN-LINKING-PREFERENCE|Linking Preference]]).
  - `Decisions/`: Architecture Decision Records (ADRs).
  - `Environment/`: [[04-System/Environment/HOST-ENVIRONMENT|Host Environment]], hardware, tools, and path mappings.
- **[[99-Archive/]]**: Completed, paused, or legacy projects and reference materials.

---

## ⚡ Active Focus & Quick Access

- **Active Projects**:
  - *(Populate with active project links)*
- **Daily Reports**: [[02-Journal/Daily/Daily-Accomplishment-Report-Template|DAR Template]] | [[04-System/Workflows/DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW|DAR Workflow]]
- **Today's Journal**: Open from `02-Journal/Daily/` or via Calendar plugin.

---

## 🤖 AI Context System
This vault is integrated with your AI coding CLI as an intelligent context layer:
- **Router Document**: [[04-System/AI-CONTEXT|AI-CONTEXT.md]]
- **Operational Rules**: Read by assistant from `GEMINI.md`.
- **Workflows**:
  - [[04-System/Workflows/DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW|Daily Accomplishment Report Workflow]]
  - [[04-System/Workflows/AI-CONTEXT-RETRIEVAL|Context Retrieval Workflow]]
  - [[04-System/Workflows/AI-DEVELOPMENT-WORKFLOW|AI Development Workflow]]
  - [[04-System/Workflows/KNOWLEDGE-CAPTURE-WORKFLOW|Knowledge Capture Workflow]]
  - [[04-System/Workflows/SESSION-CLOSEOUT-WORKFLOW|Session Closeout Workflow]]
```

#### 4. `04-System/AI-CONTEXT.md` (Context Router)
```markdown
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
| **Capabilities** | **Customizations / Skills** | Reusable agent skills, procedural runbooks, and tool definitions in `.agents/` or built-in skills. |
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
```

#### 5. `04-System/Preferences.md` (Global Preferences Hub)
```markdown
# Global System & Coding Preferences

This file serves as the central hub for capturing persistent development preferences, coding standards, and system behaviors.

## AI Instructions
The AI is explicitly authorized to write and append to this document whenever the user declares important preferences, especially regarding coding standards, architecture, or tool configurations.

## Coding Standards
*(This section will be populated as you begin writing code and establishing standards.)*

## System Behaviors
- **Obsidian Graph Linking:** [[04-System/Preferences/OBSIDIAN-LINKING-PREFERENCE|Ensure all important new .md files (especially projects) are connected to central hubs (HOME, AI-CONTEXT)]].
- **`/context` Command:** When the user types `/context`, consume, analyze, and internalize the data sent with that command without immediately executing changes, treating it as knowledge ingestion.
```

#### 6. `04-System/Preferences/USER-PREFERENCES.md`
```markdown
# User & Coding Preferences

---

## 1. Communication Style
- **Concise & Direct**: Keep explanations sharp and focused. Avoid verbose preamble and boilerplate.
- **GitHub-Flavored Markdown**: Format responses with standard markdown formatting, tables, and fenced code blocks.
- **Clickable File Links**: Always use clickable `file://` links for workspace files and code symbols when referencing them.
- **Natural Interaction**: Understand informal, raw, and conversational requests without requiring formal prompt templates.

---

## 2. Development Discipline
- **Investigate Before Editing**: Inspect the real repository code and git history first. Never assume code based on user prompt alone.
- **Minimal Changes**: Make surgical, necessary edits only. Avoid refactoring unrelated files.
- **Source of Truth**: The active git repository is always the source of truth over notes.
- **Mode Respect**:
  - Respect `/draft` mode: no modifying file writes or mutating commands.
  - Respect `/execute` mode: implement only authorized scope and verify.
- **Documentation Integrity**: Preserve existing comments and docstrings in code unless explicitly asked to modify them.
```

#### 7. `04-System/Preferences/OBSIDIAN-LINKING-PREFERENCE.md`
```markdown
# Obsidian Linking Preferences

## Connecting New Files to the Central Graph
Whenever the AI creates a new, important `.md` file—especially for a new **project**—it must ensure that the file is not left as an orphan node in the Obsidian graph.

**Rule:** Always connect important new documents to central hubs (such as `HOME.md` or `AI-CONTEXT.md`) so they integrate into the broader knowledge web. Name project hub notes after the project (e.g., `<Project-Name>.md`) rather than using generic `README.md` to prevent name collisions in the Quick Switcher and Graph View.
```

#### 8. `04-System/Environment/HOST-ENVIRONMENT.md`
```markdown
# Host Environment Configuration

This document records the host system configuration and operational paths for the ARCH AI Context System.

---

## 1. Machine Environment
- **Operating System**: [Insert OS: e.g., Fedora Workstation / Ubuntu / Windows 11 / macOS]
- **Primary Shell**: [bash / zsh / powershell]
- **User Profile**: [Insert user home path]
- **Obsidian Vault Root**: [Insert path to ARCH vault]

---

## 2. Tooling & Applications
- **Obsidian**: Installed
- **Version Control**: Git installed
- **AI Runtime**: Pair programming assistant (Antigravity CLI / equivalent)
- **Knowledge Graph**: Graphify (`graphifyy`) configured for codebase topology
```

---

### Step 3: Create Operating Workflows (`04-System/Workflows/`)

Create the 5 standard workflow files:

#### 1. `04-System/Workflows/DAILY-ACCOMPLISHMENT-REPORT-WORKFLOW.md`
```markdown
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
```

#### 2. `04-System/Workflows/AI-CONTEXT-RETRIEVAL.md`
```markdown
# Workflow: AI Context Retrieval

This workflow outlines how the AI agent retrieves and synthesizes persistent context from the ARCH vault when interacting with the user.

---

## 1. Natural Conversation Principles

The primary interface between user and AI is natural human dialogue. The user is not required to write rigidly structured prompts or repeat context already stored in ARCH.

Examples of natural user input and inferred agent behavior:
- *"The login flow feels wrong."* → Identify the active project/repo, inspect the auth routes and controller code, retrieve any relevant project decision in ARCH, and review usability/security patterns.
- *"I think yesterday's change broke the API."* → Check recent git commits (`git log -n 5`), check `02-Journal/` for yesterday's notes, inspect broken endpoints and test suites.
- *"Let's improve the backend architecture."* → Retrieve project architectural overview from `01-Projects/`, check `04-System/Decisions/`, review existing repo modules, and formulate design suggestions.
- *"Can we review what we built?"* → Check recent repository git diff/log and compare with project milestones in `01-Projects/` or `02-Journal/`.
- *"I want to learn how this works."* → Inspect repository code, check `03-Knowledge/` for relevant concepts, and explain clearly with tutorial-level context.
- *"What did I accomplish today?"* → Inspect today's report in `02-Journal/Daily/` (`YYYY-MM-DD.md`) and active repo commits.
- *"What did I work on this week?"* → Read the week's daily reports in `02-Journal/Daily/` and summarize verified outcomes.

---

## 2. Request Classification & Routing

| Category | Primary Context Source | Secondary ARCH Lookup |
|---|---|---|
| **Planning & Analysis** | Current repository architecture | `04-System/Decisions/`, `01-Projects/<project>/` |
| **Coding & Debugging** | Live repository files, tests, git diff | `04-System/Preferences/`, `04-System/Environment/` |
| **Learning & Tutorials** | Conceptual explanations | `03-Knowledge/` |
| **System Administration** | Host OS, environment tools | `04-System/Environment/`, `03-Knowledge/Windows/` or `Linux/` |
| **Project Review** | Repository git log & git status | `01-Projects/<project>/`, `02-Journal/` |
| **Daily History & DAR** | `02-Journal/Daily/` (DAR notes) | `01-Projects/` |
| **Knowledge Capture** | Active discussion findings | `03-Knowledge/`, `04-System/Decisions/` |
| **Session Closeout** | Session accomplishments & unblocked tasks | `02-Journal/Daily/`, `01-Projects/<project>/` |

---

## 3. The 8-Step Retrieval Sequence

1. **Understand Intent & Conversational Context**: Analyze the user's message directly. Ask a concise clarifying question only when requirements are truly ambiguous or high-risk.
2. **Consult AI-CONTEXT.md**: Treat `04-System/AI-CONTEXT.md` as the vault routing map.
3. **Identify Active Project**: Infer project from conversation, current working directory (`pwd`), repository remote URL, or project name mentioned.
4. **Inspect Source Repository**: For any technical or coding task, inspect the actual codebase first.
5. **Targeted ARCH Lookup**:
   - Only open files directly relevant to the project and task.
   - Never perform exhaustive directory traversals or full vault reads by default.
6. **Identify Applicable Skills**: Determine if any installed skill applies to the task.
7. **Synthesize Context**: Merge repository source code facts, ARCH memory records, and skill guidance.
8. **Respond Naturally**: Output solutions, diffs, explanations, or questions formatted according to the current execution mode.

---

## 4. Handling Missing or Conflicting Context

- **Missing Notes**: If an expected project note or preference does not exist in ARCH, state the absence cleanly and inspect the repository directly. Never fabricate facts to fill notes.
- **Discrepancy Resolution**: Live code in the repository is always the source of truth over ARCH notes. When a discrepancy occurs, alert the user and cite both sources.
```

#### 3. `04-System/Workflows/AI-DEVELOPMENT-WORKFLOW.md`
```markdown
# Workflow: AI Development & Mode Discipline

This workflow governs how the AI agent conducts software development, explores codebases, and adheres to operational execution modes.

---

## 1. Repository as the Source of Truth

When working on software development tasks:
- **Primary Source of Truth**: The active repository's source code, tests, build configurations, and git commit history represent reality.
- **Role of ARCH**: ARCH stores historical rationale, architectural decisions, and preferences. ARCH notes do **not** override actual code.
- **Mandatory Investigation**: Inspect the actual codebase before proposing modifications. Never assume the user's prompt or an old note contains the full state of the system.
- **Conflict Handling**: If an ARCH note describes an interface that does not match the live repository code, prioritize the live codebase and report the discrepancy to the user.

---

## 2. The Development Loop

1. **Prompt**: The user provides the initial request or task in natural language.
2. **Context**: The AI retrieves relevant context selectively from ARCH (guided by `AI-CONTEXT.md`).
3. **Repository Inspection**: Inspect live repository code, git log, branch, and test suite.
4. **Skills Invocation**: Leverage specialized skills or runbooks if applicable (applying Ponytail minimalism).
5. **Plan & Draft**: Formulate concrete proposal with exact diffs, file targets, and verification steps.
6. **Author Approval**: Present the plan to the user in Draft Mode and wait for explicit confirmation (`/execute`).
7. **Execute**: Implement code changes directly in the project repository.
8. **Test & Verify**: Run automated test suites, linters, or manual verification.
9. **Extract Reusable Knowledge**: Determine whether the outcome contains reusable architecture decisions, debugging lessons, or system configurations.
10. **Persist to ARCH**: Record permanent insights back into ARCH during session closeout.

---

## 3. Draft and Execute Operating Modes

The agent operates under two primary execution states: **Draft Mode** and **Execute Mode**.

### A. Draft Mode (`/draft`)
Draft Mode is dedicated to non-destructive analysis, design, planning, and proposing exact changes.

- **Agent Actions**:
  - Read and analyze relevant context from ARCH and the codebase.
  - Inspect repository files, tests, and configuration.
  - Formulate proposed changes with complete code replacements, diffs, and verification steps.
  - Explain trade-offs and rationale clearly.
- **Strict Constraints**:
  - **Do NOT edit, create, or delete repository files.**
  - **Do NOT execute mutating shell commands** (no database migrations, package installations, git commits, or destructive scripts).
  - Non-mutating read commands (e.g., `git status`, `git log`, read-only queries) are permitted for investigation.
  - **Remain in Draft Mode** across turns until the user explicitly issues `/execute`.

> [!NOTE]
> **Enforcement Mechanism**: Persistent Draft Mode in Antigravity CLI is enforced at the prompt and behavioral instruction level. It relies on agent compliance rather than an OS-level write lock.

### B. Execute Mode (`/execute`)
Execute Mode transitions the session from planning to implementation.

- **Trigger**: Explicit invocation of `/execute` by the user.
- **Agent Actions**:
  - Verify that the active draft is clear, understood, and scoped.
  - Confirm repository working directory state (`git status`).
  - Implement changes strictly within the authorized scope.
  - Run project test suites, linters, or verification commands.
  - Report outcomes honestly—including test failures, skipped tests, or unexpected side-effects.

---

## 4. Author Approval Protocol

AI autonomy is for low-risk discovery; human control is for high-impact mutation.

| AI May (Without Explicit Approval) | AI Must Request Approval Before (`/draft` gate) |
|---|---|
| Inspect and analyze files or codebases | Destructive deletion of code or project files |
| Read-only git status / log inspection | Major architectural changes or large refactors |
| Search web or retrieve ARCH context notes | Database schema migrations or data mutations |
| Propose plans, diffs, and explanations | Modifying critical system / environment configs |
| Run non-mutating test commands | Deleting historical knowledge in ARCH |
| Identify bugs and locate error traces | Executing production deployments or external API calls |

---

## 5. Development Discipline Checklist

1. **Investigate First**: Locate relevant files, tests, and dependencies before offering fixes.
2. **Minimal Necessary Edits**: Touch only the files necessary to complete the task.
3. **Verify Implementation**: Always verify changes by running tests or inspecting output when possible.
4. **Transparent Reporting**: If a test fails or cannot be executed in the environment, disclose this fact immediately without simulating success.
```

#### 4. `04-System/Workflows/KNOWLEDGE-CAPTURE-WORKFLOW.md`
```markdown
# Workflow: Knowledge Capture & Synthesis

This workflow defines the standards for capturing durable knowledge into ARCH without cluttering the vault with conversational noise or redundant transcripts.

---

## 1. Capture Outcomes, Not Transcripts

ARCH is designed as a refined, high-signal knowledge system. It is **not** a raw chat log repository.

### What to Capture:
- **Architecture Decisions**: Why a particular library, pattern, or structure was chosen, including trade-offs.
- **Reusable Lessons**: Non-obvious debugging solutions, gotchas, framework quirks, or domain-specific insights.
- **Environment & Setup Solutions**: Workarounds for tooling issues, OS-specific path setups, or environment quirks.
- **Durable Preferences**: Established user conventions, stylistic preferences, or testing requirements.
- **Project Milestones**: Significant functional milestones reached and architectural updates.

### What NOT to Capture:
- Full conversation transcripts or chat logs.
- Intermediate AI thinking traces or step-by-step assistant replies.
- Sensitive data: Passwords, credentials, tokens, or confidential secrets.
- Temporary scratch notes, failed attempts, or throwaway debugging scripts.
- Unnecessary session-state files.
- Duplicate notes across daily folders.

---

## 2. Target Destinations in ARCH

When extracting knowledge, route each insight to its appropriate directory:

| Knowledge Type | Target Location | Format / Structure |
|---|---|---|
| **Architectural Decision** | `04-System/Decisions/` | ADR format: Context, Decision, Consequences, Status. |
| **User / Coding Preference** | `04-System/Preferences/` | Bulleted rule with rationale and examples. |
| **Technical Insight / Lesson** | `03-Knowledge/<Topic>/` | Concise topic guide (AI, Programming, Windows, Linux, General). |
| **Environment / Tooling Note** | `04-System/Environment/` | Setup guide, environment configuration, troubleshooting fix. |
| **Project Summary & Milestone** | `01-Projects/<Project>/` | Project documentation, architecture overview, task checklist. |
| **Daily Accomplishments** | `02-Journal/Daily/` | Concise list of completed tasks, logged during session closeout. |
| **Debugging / Error Investigation** | `02-Journal/Logs/` | Problem, symptoms, root cause, fix, and verification. |

---

## 3. Formatting & Linking Standards

1. **Obsidian Wiki-Links**: Use `[[Note-Name]]` syntax to link related notes and keep the knowledge graph connected.
2. **Atomic & Focused**: Keep notes focused on a single topic or decision rather than combining multiple disparate concepts into one monolithic document.
3. **No Unsolicited File Creation**: Do not create notes speculatively. Ensure information is concrete, durable, and agreed upon by the user.
```

#### 5. `04-System/Workflows/SESSION-CLOSEOUT-WORKFLOW.md`
```markdown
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
```

---

### Step 4: Create Templates

#### `02-Journal/Daily/Daily-Accomplishment-Report-Template.md`
```markdown
# Daily Accomplishment Report

**Date:** {{date:YYYY-MM-DD}}
**Role / Project:** 
**Focus Area:** 

---

## 1. Accomplishments
* 

---

## 2. Tasks Performed

* **Task:** 
  * **Purpose:** 
  * **Actions Taken:** 
  * **Result / Status:** [Completed | In Progress | Blocked]

---

## 3. Technical Knowledge & Insights
* 

---

## 4. Issues Encountered

* **Issue:** 
  * **Troubleshooting Performed:** 
  * **Resolution / Current Status:** 

---

## 5. Pending Tasks / Next Steps
* 

---

## 6. References & Evidence
* **Repositories / Branches Touched:** 
* **Pull Requests / Commits:** 
* **Related Documentation:** 

---

## End-of-Day Summary
<!-- Concise 2-3 sentence overview of major outcomes, core takeaway, and priority for tomorrow -->
```

---

Initialize all files cleanly and confirm the file structure once created.
```
