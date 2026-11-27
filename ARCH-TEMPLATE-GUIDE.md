# 📝 ARCH Document Template Guide (Beginner-Friendly)

Welcome to the **ARCH Template Guide**! Even if you have never used a terminal or command line before, this guide will walk you through everything step by step.

You will learn how to:
1. **Insert ready-made templates** into your notes with 2 clicks.
2. **Open the built-in terminal inside Obsidian** (no external black windows needed).
3. **Run AI assistants** like **Antigravity (`agy`)** and **OpenCode (`opencode`)** right inside your vault folder.
4. **Have the AI write and fill out templates for you** automatically.

---

## ⚡ Quick Comparison: Which Method Should You Use?

| Method | Technical Level | Best For | How to Do It |
| :--- | :---: | :--- | :--- |
| **Method 1: Obsidian Templater** | 🟢 **Zero Tech** | Writing notes yourself with automatic dates & headings | Press **`Alt + E`** in any note |
| **Method 2: Antigravity AI Chat** | 🟢 **Zero Tech** | Asking the AI to create & fill the note for you | Just type in chat: *"Create today's daily log..."* |
| **Method 3: Built-in Terminal** | 🟡 **Easy (Follow Steps)** | Running `agy` or `opencode` directly inside Obsidian | Press **`Ctrl + P`** ➔ Type **`Terminal: Open`** ➔ Type **`agy`** |

All template files are stored in:  
📁 **[`04-System/Templates/`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates)**

---

## 🟢 Method 1: The Easiest Way — Insert a Template in Obsidian

You can insert clean layouts (daily logs, architectural decisions, project specs) into any note in seconds.

### Step-by-Step Instructions:

1. **Open Obsidian** and look at your left sidebar (the file explorer).
2. **Create a new note**:
   - Click the **New Note** icon (the small pencil/paper icon at the top of the sidebar), or press **`Ctrl + N`**.
3. **Trigger the Template Menu**:
   - Press **`Alt + E`** on your keyboard.
   - *(Alternative)*: Click the **Templater icon** on the far-left vertical ribbon toolbar (it looks like a small document with an open fold).
4. **Choose your template**:
   - A dropdown list will appear at the top of your screen:
     - 📋 [`Daily-Log-Template`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/Daily-Log-Template.md) — For your end-of-day summary.
     - 🏛️ [`ADR-Template`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/ADR-Template.md) — For recording an important technical decision.
     - 📐 [`Spec-Template`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/Spec-Template.md) — For planning a new feature or project.
     - 💡 [`Knowledge-Note-Template`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/Knowledge-Note-Template.md) — For saving cheatsheets and tutorials.
     - 🚨 [`IT-Incident-Template`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/IT-Incident-Template.md) — For logging an issue, outage, or bug fix.
   - Use your arrow keys or mouse to click the template you want.
5. **Answer the pop-up prompt (if asked)**:
   - Some templates will show a small box asking for a **Project Name** or **Role**.
   - Simply type your answer (for example: `MyWebsite` or `General`) and press **Enter**.
6. **Done!** The template instantly expands with today's date, tags, and formatted sections ready for you to write in.

> [!TIP]
> **What if pressing `Alt + E` does nothing?**
> Click the **Gear icon** (Settings) in the bottom-left corner of Obsidian ➔ Click **Community plugins** ➔ Make sure **Templater** is toggled ON (green).

---

## 💻 Method 2: How to Open the Obsidian Terminal Plugin

Your vault includes a built-in terminal plugin. This allows you to run tools like **Antigravity CLI (`agy`)** or **OpenCode (`opencode`)** directly inside Obsidian without opening the Windows Start Menu or switching windows!

### Step 1: Open the Terminal Window

You have 3 easy ways to open the terminal. **Option A is the most reliable**:

#### Option A: Using the Command Palette (Recommended)
1. In Obsidian, press **`Ctrl + P`** on your keyboard (this opens the master action search).
2. In the search box, type:
   ```text
   Terminal: Create new integrated terminal
   ```
3. Press **Enter**.
4. A new tab or split pane opens displaying a terminal prompt!

#### Option B: Using the Left Ribbon Icon
1. Look at the very left edge of Obsidian (the narrow vertical strip with icons).
2. Look for the **Terminal icon** (it looks like `>_` or a small monitor).
3. Click it once. The terminal will appear at the bottom or side of your screen.

#### Option C: Right-Clicking Any Folder
1. In the file explorer on the left, right-click on any folder (or your vault name at the top).
2. Click **Open in Terminal**.

---

### Step 2: Make Sure You Are in the Right Folder

When the terminal opens, it automatically starts in your vault root folder:
```powershell
C:\Users\USER\Desktop\AIBrain>
```

If you ever want to confirm where you are, type:
```powershell
pwd
```
...and press **Enter**. It should display `C:\Users\USER\Desktop\AIBrain`.

If for any reason you are in another folder, type this command and press **Enter**:
```powershell
Set-Location "C:\Users\USER\Desktop\AIBrain"
```

---

### Step 3: Launch Antigravity AI (`agy`) in the Terminal

To start a pair-programming session with Antigravity right in your vault:

1. In the terminal, type:
   ```powershell
   agy
   ```
2. Press **Enter**.
3. Antigravity will start up, load your workspace rules ([`GEMINI.md`](file:///C:/Users/USER/Desktop/AIBrain/GEMINI.md)), and show an interactive chat prompt.
4. You can now type your question or request naturally!

> [!NOTE]
> **How to exit Antigravity:** When you are done, type `/exit` or press **`Ctrl + C`** to return to your normal command line.

---

### Step 4: Launch OpenCode (`opencode`) in the Terminal

**OpenCode** is another terminal agent that can generate notes and code quickly.

1. In the terminal, type:
   ```powershell
   opencode
   ```
2. Press **Enter**.
3. OpenCode will launch its interactive session.
4. Type your instructions (e.g. *"Create a daily log for today"*).
5. To exit, type `/exit` or press **`Ctrl + C`**.

---

## 🤖 Method 3: Asking Antigravity AI to Create Documents (Hands-Free)

You don't even have to open template files yourself. You can just talk to Antigravity AI in plain English, and it will read the template, fill it in, and save it in the correct folder!

### Easy Copy-Paste Prompts:

#### 1. Daily Accomplishment Report (End of Work Day)
> *"Create today's daily accomplishment report in 02-Journal/Daily/ using our daily log template. Today I worked on setting up my Obsidian plugins, configured the terminal, and tested my templates."*

#### 2. Architecture Decision Record (ADR)
> *"Draft an ADR in 04-System/Decisions/ using our ADR template: we decided to use SQLite for our local database because it requires zero server setup."*

#### 3. Feature or Project Specification
> *"Use our spec template to draft a software specification in 01-Projects/ for a new user registration form."*

#### 4. Saving a New Knowledge Note or Cheat Sheet
> *"Create a new note in 03-Knowledge/Programming/ using our knowledge note template explaining basic Git commands like git status, add, and commit."*

#### 5. Session Closeout (Wrap Up Everything)
> *"Close out this session and log our accomplishments into today's daily note."*

---

## ⚡ Method 4: 1-Line OpenCode Commands (Power User Shortcut)

If you have the Obsidian terminal open and want to generate a note in one single line without entering an interactive chat, copy and paste any of these commands:

```powershell
# 1. Create today's daily log instantly
opencode run "Using 04-System/Templates/Daily-Log-Template.md, create today's daily report in 02-Journal/Daily/ noting that we configured Obsidian terminal and templates."

# 2. Create an Architecture Decision Record (ADR)
opencode run "Draft an ADR in 04-System/Decisions/ using 04-System/Templates/ADR-Template.md for choosing PowerShell over Command Prompt."

# 3. Create a brand-new custom template
opencode run "Create a new Meeting-Minutes-Template.md in 04-System/Templates/ with attendees, agenda items, decisions, and action checkboxes."
```

---

## 📚 The 5 Standard Templates in ARCH (Where They Live)

Here is a quick reference guide to what each built-in template does:

| Template Name | What It Is For | Where Notes Are Saved |
| :--- | :--- | :--- |
| [**`Daily-Log-Template.md`**](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/Daily-Log-Template.md) | Tracking what you did today, issues solved, and tomorrow's tasks. | [`02-Journal/Daily/YYYY-MM-DD.md`](file:///C:/Users/USER/Desktop/AIBrain/02-Journal/Daily) |
| [**`ADR-Template.md`**](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/ADR-Template.md) | Recording why you chose a specific technology, design, or tool. | [`04-System/Decisions/`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Decisions) |
| [**`Spec-Template.md`**](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/Spec-Template.md) | Planning out a new feature, goals, acceptance checklist, and diagrams. | [`01-Projects/<Project-Name>/`](file:///C:/Users/USER/Desktop/AIBrain/01-Projects) |
| [**`Knowledge-Note-Template.md`**](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/Knowledge-Note-Template.md) | Writing a how-to guide, language cheat sheet, or tool tutorial. | [`03-Knowledge/<Category>/`](file:///C:/Users/USER/Desktop/AIBrain/03-Knowledge) |
| [**`IT-Incident-Template.md`**](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates/IT-Incident-Template.md) | Documenting a bug, error trace, fix steps, and prevention rules. | [`02-Journal/Logs/`](file:///C:/Users/USER/Desktop/AIBrain/02-Journal/Logs) |

---

## 🛠️ How to Create a Brand New Template Yourself

Want to create your own template (e.g. *Meeting Minutes*, *Book Review*, *Project Plan*)?

### Step 1: Create the template file
1. In Obsidian's left file list, click on the **[`04-System/Templates/`](file:///C:/Users/USER/Desktop/AIBrain/04-System/Templates)** folder.
2. Right-click the folder and choose **New note**.
3. Name it something clear, like `Meeting-Notes-Template.md`.

### Step 2: Paste this starting blueprint

```markdown
---
type: meeting
date: <% tp.date.now("YYYY-MM-DD") %>
project: <% tp.system.prompt("Project Name:", "General") %>
tags:
  - meeting
---

# Meeting: <% tp.file.title %>

**Date:** <% tp.date.now("YYYY-MM-DD") %>  
**Attendees:** 

---

## 1. Agenda
* Topic 1
* Topic 2

---

## 2. Key Discussions & Decisions
* 

---

## 3. Action Items (Checklist)
- [ ] Task 1 (Assigned to: )
- [ ] Task 2 (Assigned to: )
```

### Magic Templater Codes Explained:
- `<% tp.date.now("YYYY-MM-DD") %>` ➔ Automatically types today's date (e.g. `2026-10-17`).
- `<% tp.file.title %>` ➔ Automatically types the title of your note.
- `<% tp.system.prompt("Project Name:", "General") %>` ➔ Pops up a friendly question asking you for the project name!

### Step 3: Test your new template
1. Make a fresh note anywhere in your vault.
2. Press **`Alt + E`**.
3. Your new `Meeting-Notes-Template` will now appear in the list!

---

## ❓ Frequently Asked Questions & Troubleshooting

### Q1: I pressed `Alt + E` and nothing happened.
1. Make sure your cursor is clicked **inside** the note body (not in the note title or sidebar).
2. Go to **Settings** (Gear icon in bottom-left) ➔ **Community plugins**.
3. Ensure **Templater** is turned ON.
4. Click the gear icon next to Templater, and verify **Template folder location** is set to `04-System/Templates`.

### Q2: How do I close the terminal when I'm done?
- Simply type `exit` in the terminal and press **Enter**.
- Or click the **X** icon on the terminal tab to close it.

### Q3: What is the difference between Antigravity (`agy`) and OpenCode (`opencode`)?
- **Antigravity (`agy`)**: Your main pair-programmer. It adheres to strict coding discipline (Ponytail anti-bloat engine), follows your [`GEMINI.md`](file:///C:/Users/USER/Desktop/AIBrain/GEMINI.md) rules, and understands your entire knowledge graph.
- **OpenCode (`opencode`)**: A fast utility agent for running 1-line generation commands in scripts and terminal windows.

### Q4: Will applying a template delete what I already wrote?
- When you press **`Alt + E`**, the template is inserted wherever your text cursor is currently located. If you have an empty note, it fills the note. If you already wrote text, it inserts below or above your cursor without deleting your text.
