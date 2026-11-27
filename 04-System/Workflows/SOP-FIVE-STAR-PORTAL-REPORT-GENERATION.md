# Standard Operating Procedure & Bot Automation Blueprint: Five Star Out-of-Route Report Generation

> **Document Type:** Operational SOP & RPA Bot Automation Blueprint  
> **Source Reference:** `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\FS OUT OF ROUTE\Addendum_Five_Star_Route_Generate Report_11242026.docx`  
> **System Developer:** Kian (LTRAE / AIBrain Telematics)  
> **Operations Reviewer:** Axcel (Fleet Telematics Reviewer)  
> **Date Added:** November 24, 2026  
> **Status:** Active Standard

> [!CAUTION]
> ### 🛑 STRICT PORTAL DISCIPLINE: READ & EXPORT ONLY (NO MUTATIONS)
> **WALANG DAPAT GALAWIN, BURAHIN, O BAGUHIN SA ANUMANG PORTAL O ACCOUNT.**
> 1. **Zero Modifications:** Strictly NEVER add, edit, or delete any Geofence, Marker, Vehicle, Driver, Object, User Account, or Report Template in either Cartrack or Vectras portals.
> 2. **No Saving over Existing Templates:** In Vectras, only click **`Generate`** (`% Generate`). Strictly **NEVER click `Save`** or **`Delete`** on the Report Properties modal.
> 3. **Export-Only Actions:** The automation bot and human operators are authorized strictly to:
>    - Log in
>    - Set the Start & End Date
>    - Click **Download / Generate** to obtain the raw `.xls` report
>    - Close or log out without saving any state changes.

---

## 1. Executive Summary

This document specifies the exact portal navigation, parameters, date-time calculation rules, and report export configurations for generating Out-of-Route (OOR) reports for **Five Star Bus Company** across its two primary telematics providers:
1. **Cartrack Philippines Portal** (`fleetapi-ph.cartrack.com` / web interface)
2. **Vectras WTrackLite Portal** (`wtracklite2.vectras-inc.com`)

This SOP serves both as a human-operator operational manual for GPS Analysts and as the technical specification for the upcoming **Headless Browser RPA Bot** (using Playwright / Chromium).

---

## 2. Universal Time Window & Date Selection Rule

For any target Operational Audit Date $D$ (e.g., `2026-11-23`):
* **Start Date & Time:** $D$ at `00:00` (e.g., `11/23/2026 00:00` or `2026-11-23 00:00`)
* **End Date & Time:** $D + 1\text{ day}$ at `00:00` (e.g., `11/24/2026 00:00` or `2026-11-24 00:00`)
* **Rationale:** A full 24-hour midnight-to-midnight cycle is captured by specifying the start of day $D$ up to the exact start of day $D+1$. Only date fields are modified by the operator; time remains locked at `00:00`.

---

## 3. Cartrack Portal Generation Protocol

```mermaid
flowchart TD
    A["Cartrack Web Portal"] --> B["Left Sidebar: Reports"]
    B --> C["Select: Geofence Visit by Geofence - Detail"]
    C --> D["Click: EXPORT (Top Right Orange Button)"]
    D --> E["Configure Parameters Dialog"]
    E --> F["Vehicle: All Vehicles\nDriver: All Drivers"]
    E --> G["Start: D 00:00\nEnd: D+1 00:00"]
    E --> H["Format: Microsoft Excel (.xls)"]
    H --> I["Click: DOWNLOAD REPORT"]
    I --> J["Save to: FS Out of Route - Portal Report\\November 2026"]
```

### 3.1 Step-by-Step UI Execution
1. **Navigation:**
   * Go to the **Reports** section on the left navigation sidebar.
   * Under **Favorites** (or *Browse All Reports*), locate:
     👉 **`Geofence Visit by Geofence – Detail`**
   * Click the orange **`EXPORT`** button in the upper-right corner.
2. **Parameters Configuration Dialog:**
   * **Tab:** `ONE-TIME`
   * **Vehicle:** `All Vehicles` (default dropdown)
   * **Driver:** `All Drivers` (default dropdown)
   * **Start Date & Time:** `MM/DD/YYYY 00:00` (e.g., `11/23/2026 00:00`)
   * **End Date & Time:** `MM/DD/YYYY 00:00` (e.g., `11/24/2026 00:00`)
   * **File Format:** Select radio button **`Microsoft Excel`** *(exports BIFF8 `.xls` binary workbook)*.
   * **Action:** Click orange **`DOWNLOAD REPORT`** button at bottom right.
3. **File Output Naming & Storage:**
   * Expected default name: `Geofence Visit by Geofence - Detail.xls` or `OFR - Nov [Dates] Car.xls`.
   * Target staging folder: `C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\`.

### 3.2 RPA Bot Selectors & Actions (Playwright)
```python
# Playwright Automation Specification for Cartrack
async def export_cartrack_oor(page, target_date):
    await page.goto("https://fleet.cartrack.com/") # or regional URL
    # 1. Open Reports
    await page.click("nav >> text=Reports")
    await page.click("text='Geofence Visit by Geofence - Detail'")
    await page.click("button:has-text('EXPORT')")
    
    # 2. Set Date Range (D 00:00 to D+1 00:00)
    d_start_str = target_date.strftime("%m/%d/%Y 00:00")
    d_end_str = (target_date + timedelta(days=1)).strftime("%m/%d/%Y 00:00")
    
    await page.fill("input[name='start_datetime']", d_start_str)
    await page.fill("input[name='end_datetime']", d_end_str)
    
    # 3. Select Excel format and Download
    await page.check("input[value='excel']")
    async with page.expect_download() as download_info:
        await page.click("button:has-text('DOWNLOAD REPORT')")
    download = await download_info.value
    await download.save_as(staging_path)
```

---

## 4. Vectras WTrackLite Portal Generation Protocol

```mermaid
flowchart TD
    V1["Vectras WTrackLite Portal"] --> V2["Top Bar: Click Reports Icon"]
    V2 --> V3["Modal: Reports List"]
    V3 --> V4["Locate Template: Out of Route (Zone in/out)"]
    V4 --> V5["Click: Pencil / Properties Icon (Maroon)"]
    V5 --> V6["Report Properties Dialog"]
    V6 --> V7["Verify Objects: 248 | Zones: 102 | Format: XLS"]
    V6 --> V8["Time Period:\nTime from: D 00:00\nTime to: D+1 00:00"]
    V8 --> V9["Click: Generate (% Generate)"]
    V9 --> V10["Download Generated .xls"]
    V10 --> V11["Save to: FS Out of Route - Portal Report\\November 2026"]
```

### 4.1 Step-by-Step UI Execution
1. **Navigation:**
   * In the top application toolbar, click the **`Reports`** icon (sheet icon next to *Places* and *History*).
   * A pop-up dialog titled **"Reports"** will appear.
2. **Template Selection:**
   * Locate the template row named:
     👉 **`Out of Route`**
     *(Type: `Zone in/out`, Format: `XLS`, Objects: `248`, Zones: `102`)*.
   * In that row, click the **Pencil / Edit Properties** icon (maroon pencil).
3. **Report Properties Configuration:**
   * **Report Name:** `Out of Route`
   * **Type:** `Zone in/out`
   * **Objects:** `All selected` (248 units)
   * **Zones:** `102 selected`
   * **Format:** `XLS`
   * **Options Checkboxes:**
     * `Ignore empty reports`: **Checked**
     * `Show coordinates`: **Checked**
     * `Show addresses`: **Unchecked**
     * `Stops`: `> 1 min`
     * `Speed limit (kph)`: `0`
   * **Time Period:**
     * `Time from`: `YYYY-MM-DD` | Hour: `00` | Minute: `00`
     * `Time to`: `YYYY-MM-DD` (Date $+1$) | Hour: `00` | Minute: `00`
   * **Action:** Click the **`Generate`** button at the bottom (`% Generate`).
4. **Download & Staging:**
   * The generated report is exported as an HTML-based `.xls` table.
   * Target staging folder: `C:\Hazel File\Report\Overspeeding\OUT OF ROUTE - FS\FS Out of Route - Portal Report\November 2026\`.

### 4.2 RPA Bot Selectors & Actions (Playwright)
```python
# Playwright Automation Specification for Vectras WTrackLite
async def export_vectras_oor(page, target_date):
    await page.goto("https://wtracklite2.vectras-inc.com/")
    # 1. Open Reports Modal
    await page.click("a[onclick*='reportsOpen']")
    
    # 2. Locate 'Out of Route' template row and click Edit Properties
    # Grid row with 'Out of Route'
    row = page.locator("#reports_report_list_grid tr:has-text('Out of Route')")
    await row.locator(".icon-edit, a[onclick*='reportsProperties']").click()
    
    # 3. Set Date Range
    d_start_str = target_date.strftime("%Y-%m-%d")
    d_end_str = (target_date + timedelta(days=1)).strftime("%Y-%m-%d")
    
    await page.fill("#dialog_report_date_from", d_start_str)
    await page.select_option("#dialog_report_hour_from", "00")
    await page.select_option("#dialog_report_minute_from", "00")
    
    await page.fill("#dialog_report_date_to", d_end_str)
    await page.select_option("#dialog_report_hour_to", "00")
    await page.select_option("#dialog_report_minute_to", "00")
    
    # 4. Click Generate
    async with page.expect_download() as download_info:
        await page.click("input[onclick*='generate']")
    download = await download_info.value
    await download.save_as(staging_path)
```

---

## 5. Integration into System Pipeline

Once files are downloaded into staging (either manually by GPS Analysts or automatically via RPA bot):
1. **Auto-Load Trigger:** `telematics_system/ui/app.py` detects files in `FS Out of Route - Portal Report\November 2026\`.
2. **Provider Separation:**
   * Vectras files &rarr; parsed into 9-column format with Lat/Lon, Geofence, and Zone Position.
   * Cartrack files &rarr; parsed into 8-column format with Geofence arrival pings.
3. **Universal Addendum Processing:**
   * `telematics_system/engine/direction_engine.py` applies NB / SB logic.
   * `telematics_system/engine/oor_processor.py` filters exempted routes (`Dingalan`, `Pantabangan-Baluga`, `San Jose-Talavera`) and executes 4-level sorting.
4. **Append Commit:**
   * Vectras &rarr; `Nov Vec Summ`
   * Cartrack &rarr; `Nov Car Summ`
