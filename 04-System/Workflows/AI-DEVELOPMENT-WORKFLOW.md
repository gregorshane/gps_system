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
