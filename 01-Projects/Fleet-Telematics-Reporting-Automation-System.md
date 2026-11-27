---
type: project
title: Fleet Telematics Reporting Automation Engine (LTRAE)
status: Active / Deployed
created: 2026-11-20
tags:
  - project/telematics
  - project/automation
  - fleet/five-star
  - fleet/cisco
  - fleet/btci
  - fleet/fnlt
  - fleet/mdl
---

# Fleet Telematics Reporting Automation Engine (LTRAE)

**Owner / Reviewer:** Gregor Shane A. Nayre (GPS Analyst) / Axcel  
**System Developer:** Kian  
**Workspace:** `C:\Users\USER\Desktop\AIBrain\telematics_system\`  
**Desktop Launcher:** [Launch_Telematics_System.bat](file:///C:/Users/USER/Desktop/AIBrain/Launch_Telematics_System.bat)

---

## 1. Project Overview & Architecture

The **Fleet Telematics Reporting Automation Engine (LTRAE)** is a local, standalone Python & Streamlit system running on the user's workstation. It automates raw telemetry data ingestion, SOP calculation, speed purging, direction tagging, driver reliever code attribution, weekly Excel masterfile appending, and executive PowerPoint presentation generation across five bus operating companies:
1. **Five Star Bus Company (FS)**
2. **Luzon CISCO Transport, Inc. (SQBLI & LCTI)**
3. **Bataan Transit Co., Inc. (BTCI)**
4. **First North Luzon Transit (FNLT)**
5. **Metro De Luxe / Maria De Leon (MDL)**

---

## 2. Directory & Component Structure

```
telematics_system/
├── analytics/
│   ├── chart_generator.py      # BAU Presentation Standard Matplotlib generator
│   ├── dynamic_aggregator.py   # Masterfile telemetry scanner & KPI calculator
│   └── ppt_generator.py        # Official 9-slide PowerPoint presentation builder
├── automation/
│   └── vectras_downloader.py   # Read-Only / Export-Only Vectras portal queue downloader
├── config/
│   └── settings.py             # Company paths, verified fleet sizes, weekly resolvers
├── connectors/
│   ├── cartrack_client.py      # Cartrack HTTP Basic Auth REST client
│   └── vectras_client.py       # Vectras API key & programmatic session client
├── engine/
│   ├── direction_engine.py     # Universal Origin-to-Province NB/SB rules
│   ├── geofence_mapper.py      # Expressway, Skyway, Outside Expressway classification
│   ├── mdl_driver_engine.py    # SFDO La Union checkpoint D1/D2 mathematical attribution
│   ├── oor_processor.py        # Out of Route route exemptions & 4-level sorting
│   └── overspeeding_processor.py # SOP speed purge (<=90), duration filtering, peak yellow fill
├── exporters/
│   └── excel_builder.py        # openpyxl workbook generator (no borders, #FFFF00 peak fill)
└── ui/
    └── app.py                  # Streamlit dashboard (Batch uploader, Explorer, Analytics)
```

---

## 3. Verified Fleet Baseline & API Details

| Company Fleet | Active Units | Telematics Provider | Source Authority |
| :--- | :---: | :--- | :--- |
| **Five Star** | **544** | Cartrack (296) + Vectras (248) | Cartrack API (`/rest/vehicles` `meta.total = 296`) |
| **CISCO** | **109** | Vectras Only | Operations Fleet Roster |
| **BTCI** | **135** | Vectras Only | Operations Fleet Roster |
| **FNLT** | **210** | Vectras Only | Operations Fleet Roster |
| **MDL** | **45** | Vectras Only | Operations Fleet Roster |

---

## 4. Key SOP Rules Codified

1. **Expressway Speed Purge**:
   * All speed pings $\le 90$ km/h on Expressway/Tollway segments are purged. Retained records require $\ge 91$ km/h.
2. **Duration Thresholds**:
   * CISCO: Duration $> 1$ min (`0:01:00`).
   * BTCI / FNLT / MDL: Duration $\ge 30$ seconds (`0:00:30`).
3. **Single Peak Speed Yellow Highlight (`#FFFF00`)**:
   * Exactly 1 peak speed highlighted per bus per day, applied strictly to the `Speed` column.
   * Longest duration wins ties.
4. **Universal Origin-to-Province Direction (NB/SB)**:
   * Origin Metro Manila &rarr; Outward Province = **Always `NB`**.
   * Province &rarr; Inward Metro Manila = **Always `SB`**.
   * Overrides local highway curves, peninsulas, and green arrow map indicators.
   * **Universal OFR Addendum**: Applied to all Out-of-Route (OFR) reports across all fleets (Column G for Cartrack, Column H for Vectras). Automated via coordinate trajectory progression and route pair matching.
5. **MDL Driver Code Attribution (D1/D2)**:
   * Checkpoint: SFDO La Union (`16.627353°, 120.317670°`).
   * Before reaching checkpoint = `D1`; after passing checkpoint = `D2`.
6. **Strict Excel Discipline**:
   * No cell borders (clean default gridlines).
   * Historical completed date tabs and `Masterlist` remain untouched and locked.

---

## 5. Portal Report Export & RPA Bot Automation Blueprint

Documented in [[04-System/Workflows/SOP-FIVE-STAR-PORTAL-REPORT-GENERATION|SOP-FIVE-STAR-PORTAL-REPORT-GENERATION.md]]:
1. **Universal Date-Time Window**:
   * Target Date $D$ &rarr; Start: $D\text{ 00:00}$; End: $(D+1)\text{ 00:00}$.
2. **Cartrack Web Portal**:
   * Path: `Reports` &rarr; `Geofence Visit by Geofence - Detail` &rarr; `EXPORT`.
   * Target: `All Vehicles`, `All Drivers`, `Microsoft Excel (.xls)`.
3. **Vectras WTrackLite Portal**:
   * Path: Top Bar `Reports` icon &rarr; `Out of Route` (Zone in/out, 248 units, 102 zones) &rarr; Pencil icon &rarr; Set date range (00:00 to 00:00 +1) &rarr; `Generate` &rarr; Download `.xls`.
4. **Integration**: Files staged in `FS Out of Route - Portal Report\November 2026\` are automatically detected and loaded via the **`⚡ Auto-Load`** button or directly fed by the upcoming headless Playwright RPA bot.
5. **Strict Portal Safety Rule (Read-Only / Export-Only)**:
   * **Inviolable constraint**: The bot and operators must NEVER add, edit, delete, or save changes to any geofence, template, vehicle, driver, or setting in Cartrack or Vectras.
   * In Vectras, only click **`Generate`**; NEVER click `Save` or `Delete`.
   * The bot is strictly restricted to selecting dates and downloading the report file.

---

## 6. Implementation Milestones & Operational Log

* **2026-11-20**: Initial architecture and deployment of LTRAE (Local Telematics Reporting Automation Engine). Core Streamlit dashboard, verified active fleet counts (544 FS, 109 CISCO, 135 BTCI, 210 FNLT, 45 MDL), 7-day rolling weekly masterfile resolver, dynamic telematics aggregator, and 9-slide PowerPoint export aligned with BAU presentation standards.
* **2026-11-24**: 
  * Ingested and deployed **Universal Addendum for OFR NB/SB Classification** (`direction_engine.py` & `oor_processor.py`).
  * Completed **Five Star Consolidated OOR Masterfile Appending** for Nov 20–23:
    * `Nov Vec Summ`: renumbered `#263`–`#277`, appended 19 retained records `#278`–`#296`, zero cell borders, centered NB/SB in Column H.
    * `Nov Car Summ`: verified `#85`–`#94` (rows 86–95), centered NB/SB in Column G.
  * Engineered **Vectras Automated Downloader Engine** (`vectras_downloader.py`) adhering strictly to Read-Only / Export-Only SOP.
  * Added **Multi-Date Selection Mode** and **Multi-File Folder Auto-Loader (`⚡ Auto-Load Files`)** in Streamlit UI.
  * Refactored `excel_builder.py` continuous index calculation to prevent numbering gaps from blank formatted rows.

