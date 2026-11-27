# Weekly Fleet Telemetry PowerPoint Generation Workflow (Five Star & Fleets) — SOP Version 3.0

> [!IMPORTANT]
> **OPERATIONAL SCOPE**: Covers weekly fleet telemetry PowerPoint presentations across five bus operators: **Five Star Bus Company, BTCI, FNLT, CISCO, and MDL** (organized into categorized folders per company) for the reporting period **October – December 2026**.

---

### Authority Reference
- **Source Document**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\FS WEEKLY REPORT\Weekly_Report_PowerPoint_SOP_version 03.docx` (SOP Version 3.0 — Agent Execution Guide)
- **Canonical Sample Presentation**: `C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\Powerpoint Sample\Weekly Report from Oct 12-18, 2026.pptx`
- **Root Working Directory (2026)**: `C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\`

---

## 1. Core Objectives & Slide-by-Slide Deliverables for Axcel

Axcel's primary task is to analyze weekly fleet telemetry datasets and generate slide-by-slide analytical insights inside the weekly PowerPoint presentations across all five operators.

### Key Mandates:
1. **Mandatory Per-Graph Insight (Bottom Text Box)**:
   - Every slide containing a graph must have its own dedicated analytical insight.
   - Must be placed inside a text box positioned at the **bottom of the slide** (approx. coordinates $x \approx 0.86\text{ in}$, $y \approx 5.86\text{ in}$, width $\approx 11.6\text{ in}$), strictly replicating the placement, font, tone, and visual layout of the sample presentation.
2. **Two Report Categories**:
   - Each graph/slide is categorized and labeled as either **Overspeeding (OS)** or **Idle (IDLE)**.
   - The generated interpretation must strictly match the exact metric displayed on that slide.
3. **Autonomous Road & Weather Research**:
   - Axcel must independently search and verify:
     - **Major Weather Disruptions**: Typhoons, tropical depressions, monsoons (Habagat/Amihan), heavy localized rainfall, and flooding.
     - **Expressway & Road Directives**: Official expressway announcements, lane/ramp closures, speed limit directives, roadworks, and traffic anomalies along key corridors (**NLEX, SCTEX, TPLEX**, and major provincial arteries).
   - Correlate these real-world events directly with telemetry spikes or drops observed during the specific 7-day period.

---

## 2. Directory & Storage Architecture

Under `C:\Gregor File\GPS Reports\WEEKLY REPORT\WEEKLY REPORT 2026\AI Works\2026\`:

```
AI Works\2026\
  └── [Month Year]\           (e.g., October 2026, November 2026)
        ├── PowerPoints\      (Target Output: Weekly Report from [Date Range].pptx)
        └── Rawdata\          (Data Source: Weekly Report from [Date Range].xlsx)
```

| Subfolder | Role / Purpose | Example File Path (Oct 12–18, 2026) |
| :--- | :--- | :--- |
| **`PowerPoints\`** | **Target Output**: Target deck where Axcel inserts the bottom text-box insights for every graph slide. | `...\[Month Year]\PowerPoints\Weekly Report from Oct 12-18, 2026.pptx` |
| **`Rawdata\`** | **Data Source**: Corresponding 13-sheet Excel workbook used to verify graph figures, week-over-week changes, and daily spikes. | `...\[Month Year]\Rawdata\Weekly Report from Oct 12-18, 2026.xlsx` |

---

## 3. Rawdata Excel Workbook Structure (Exact 13-Sheet Layout)

Each weekly Excel workbook in the `Rawdata\` folder contains exactly **13 worksheets** structured across four functional groups:

| Tier / Group | Sheet Names | Count | Analytical Purpose & Usage |
| :--- | :--- | :---: | :--- |
| **1. Main Summary** *(Primary Reference)* | `"OS Summary"`<br>`"IDLE Summary"` | 2 | Processed weekly summary tables extracted from raw telemetry logs. Primary data source behind the PowerPoint graphs. |
| **2. Consolidated Weekly Logs** | `"Overspeeding"`<br>`"Idle"` | 2 | Combined 7-day raw incident logs for the current reporting period across all bus units. |
| **3. Prior Week Benchmark** | `"Previous OS"`<br>`"Previous Idle"` | 2 | Preceding 7-day dataset. Compare against current figures to state whether performance improved or worsened. |
| **4. Daily Breakdown Logs** | Date-labeled tabs<br>*(e.g., `"Oct 18"` to `"Oct 24"`)* | 7 | Individual daily logs for each day of the week. Use to isolate exact spike dates caused by weather or expressway advisories. |

---

## 4. Slide Deck Architecture & Anatomy (7 Slides)

Derived from the verified canonical reference (`Weekly Report from Oct 12-18, 2026.pptx`):

| Slide | Title / Category | Embedded Chart Type | Required Analytical Content & Text-Box Insight |
| :---: | :--- | :---: | :--- |
| **1** | **Title Slide** | None | • Title: `Overspeeding and Idle Weekly Report`<br>• Subtitle: `GPS Data Management` |
| **2** | **Weekly-Based Frequency** | `chart1.xml` (Bar Chart) | • Road Classification breakdown: **Expressway vs. Provincial Roads**.<br>• Compares current week vs. previous week volumes and percentage changes.<br>• Threshold note: *"Note: This shows the threshold of 80kph for Expressway"*.<br>• Bottom text box: Identifies primary driver behavior and trip schedule demands. |
| **3** | **Overspeeding Behavioral Frequency** | `chart2.xml` (Bar Chart) | • Evaluates incidents per trip / operational frequency across operating lines.<br>• Compares Cagayan Line, Western Line, Dagupan Line, etc.<br>• Bottom text box: Highlights high-incident lines relative to total trip dispatches. |
| **4** | **Overspeeding Geofence Frequency** | `chart3.xml` (Bar Chart) | • Line contributions to total weekly incident volume (e.g., Dagupan Line: 30% / 17.8K of 59.2K events).<br>• Bottom text box: Pinpoints exact recurring corridor hotspots (e.g., SCTEX Mabalacat Pampanga to TPLEX Baculong Victoria). |
| **5** | **Overspeeding Weekly Frequency** | `chart4.xml` (Bar Chart) | • Day-to-day distribution across the 7-day period (Monday to Sunday).<br>• Bottom text box: Highlights peak operational windows (e.g., Friday to Sunday contributing 45% of total events) driven by weekend passenger surge. |
| **6** | **Time-Based Frequency** | `chart5.xml` (Line Chart) | • Hourly telemetry distribution (24-hour cycle).<br>• Bottom text box: Identifies critical operational windows (e.g., afternoon operations between 10:00 AM and 5:00 PM accounting for ~47% of incidents). |
| **7** | **Closing Slide** | None | • `Thank You!` |

---

## 5. Step-by-Step Execution Workflow for Axcel (5 Steps)

```
Step 1: Wait for Covered Dates
  └── Do not start generating or editing any PowerPoint file until Gregor provides the 7-day covered dates.

Step 2: Locate Matching Files
  └── Open target monthly folder and retrieve matching .xlsx from Rawdata and target .pptx from PowerPoints.

Step 3: Analyze Data & Week-over-Week Trends
  └── Check OS vs Idle per slide; cross-check "OS Summary"/"IDLE Summary" vs "Previous OS"/"Previous Idle"; inspect 7 daily tabs.

Step 4: Research Expressway Directives & Weather Disruptions
  └── Autonomously research typhoons, monsoon rainfall, and NLEX/SCTEX/TPLEX/provincial advisories for the exact 7-day period.

Step 5: Insert Bottom Text-Box Insights per Graph Slide
  └── Add clean text box at the bottom of every graph slide with concise, data-backed insight and external road/weather context.
```

1. **Step 1 — Wait for Covered Dates**: Do not start generating or editing any PowerPoint file until the exact 7-day covered dates for the target week are explicitly provided by Gregor.
2. **Step 2 — Locate Matching Files**: Open the corresponding monthly folder and retrieve the matching `.xlsx` file from `Rawdata` and target `.pptx` file from `PowerPoints`.
3. **Step 3 — Analyze Data & Week-over-Week Trends**: For each slide, check whether the graph displays Overspeeding or Idle data. Cross-check `"OS Summary"` / `"IDLE Summary"` against `"Previous OS"` / `"Previous Idle"` to quantify improvements or increases, and inspect the 7 daily tabs to pinpoint exact spike dates.
4. **Step 4 — Research Expressway Directives & Weather Disruptions**: Search official advisories, news reports, and weather bulletins covering the exact 7-day date range to identify typhoons, heavy rainfall, expressway roadworks, closures, or traffic directives (e.g., along NLEX, SCTEX, TPLEX, and provincial routes) that impacted bus operations.
5. **Step 5 — Insert Bottom Text-Box Insights per Graph Slide**: Add a clean text box at the bottom of every slide containing a graph (matching the sample PPT's layout and styling). Write a concise, data-backed insight explaining the chart's trend, week-over-week comparison, and relevant road/weather impact.
