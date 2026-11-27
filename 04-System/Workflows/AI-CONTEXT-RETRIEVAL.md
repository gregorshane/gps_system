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
