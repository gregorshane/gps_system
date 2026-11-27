# CISCO Out of Route (OFR) Daily Processing Workflow (Vectras Only)

> [!IMPORTANT]
> **COMPANY SCOPE**: This SOP and workflow are **DEDICATED EXCLUSIVELY TO CISCO FLEET OPERATIONS**.  
> CISCO uses **VECTRAS ONLY** &mdash; there is **NO Cartrack** export for CISCO.

---

### Authority Reference
- **Source Document**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\CISCO OUT OF ROUTE\SOP_CISCO_Cleaning_OFR_and_Out_of_Route_Report.docx`
- **Universal Addendum**: `C:\Gregor File\GPS TEAM WHEREABOUTS\AI Works\Task Instructions\CISCO OUT OF ROUTE\Universal_Addendum_OFR_NB_SB_Classification.docx` (Effective across all bus groups)
- **Assigned Fleet**: **CISCO Fleet**

---

## 1. File Locations & Structure (CISCO Dedicated)

### Master Consolidated Report File (Destination)
- **Folder**: `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route Report\`
- **File**: `CISCO OFR Report_[Month].xlsx` (e.g. `CISCO OFR Report_November.xlsx`)
- **Active Sheet**:
  - `[Month] Vec Summ` (e.g. `Nov Vec Summ`) &mdash; **9 Columns (A to I)**.
  - *No Cartrack sheet needed or used for CISCO.*

### Raw Source Files Directory (Portal Reports)
- **Path**: `C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\CISCO Out of Route - Portal Report\`
- **Provider**: **Vectras Only**
- **Naming Convention**: `OFR - [Date] Vec.xls` (or `OFR - [DateRange] Vec.xls`)

---

## 2. Axcel Instruction & Calibration Protocol

1. **Fleet Isolation**: Strictly operate within CISCO folders and files. Never mix with Five Star (`OUT OF ROUTE - FS`).
2. **Trigger-Based Initiation**: Wait for explicit instructions/go-signal from Gregor before opening or mutating files.
3. **Strict Date Scope**: Process only the specific date range assigned by Gregor.
4. **Pre-Append Duplicate Check**: Verify that target dates are not already recorded in the CISCO summary sheet before appending.
5. **Monthly Cleanliness**: Never keep prior months' records in the new month's master file (magtira lamang ng isang sample reference row kung kinakailangan para sa formatting).

---

## 3. Worksheets & Column Layout (9 Columns A to I)

| Col | Field Name | Source / Rule |
| :---: | :--- | :--- |
| **A** | `#` (Index) | Sequential numbering (`1, 2, 3...`) |
| **B** | `Route` | Pure text from `Object` (e.g., `Cubao`, `Pasay`, `Avenida`) |
| **C** | `Bus No.` | Pure numeric digits from `Object` (e.g., `101`, `3622`) |
| **D** | `Date` | Extracted from **`Zone in`** (`YYYY-MM-DD`) |
| **E** | `Time` | Extracted from **`Zone in`** (`HH:MM:SS`) |
| **F** | `Geofence` | Exact copy of `Zone name` |
| **G** | `Zone Position / Address` | Exact coordinates from `Zone position` |
| **H** | `NB / SB` | Bound (`NB` / `SB` / blank for OPS) |
| **I** | `Remarks` | Operational status / OPS confirmation remarks |

---

## 4. Extraction & Transformation Steps (Vectras Only)

1. **Flatten All Units**: Ingest every bus unit block in the Vectras export that has recorded violations without skipping any unit.
2. **Object Splitting**: From `Object: [Route] [BusNo]`, parse text into Col B (`Route`) and numbers into Col C (`Bus No.`).
3. **Mandatory 'Zone in' Timestamp**: Strictly use **`Zone in`** for Date (Col D) and Time (Col E). Never use `Zone out`.
4. **Geofence & Position**: Copy `Zone name` into Col F and coordinates from `Zone position` into Col G.
5. **Universal Addendum: Mandatory NB / SB Classification (Column H)**:
   - Sa bawat Out-of-Route event bago i-finalize ang report, obligasyon nang itala ang direksyon ng biyahe:
     - **`NB` (Northbound)**: Pataas / papuntang probinsya (e.g. galing Cubao, Avenida, o Pasay patungong norte gaya ng San Fabian, Cabanatuan, Alaminos, etc.).
     - **`SB` (Southbound)**: Pababa / papuntang Metro Manila o timog (e.g. galing probinsya pabalik sa Cubao, Avenida, o Pasay).
   - **Methodology**:
     - *GPS History & Trajectory Check*: Suriin ang kasaysayan ng biyahe sa Vectras portal sa eksaktong petsa at oras ng violation, o ang sunod-sunod na geofence hits / coordinates (bumababa ang latitude kapag southbound pabalik sa Manila; tumataas kapag northbound).
     - *Universal Origin/Destination Rule*: Galaw patungong probinsya = awtomatikong **`NB`**; galaw pabalik sa Metro Manila terminals = awtomatikong **`SB`**.
   - **Standardized Entry**: Eksaktong **`NB`** o **`SB`** uppercase lamang sa **Column H** (kasunod ng Zone Position sa Col G).

---

## 5. Mandatory Sorting & Final Calibration

1. **Mandatory 4-Level Ascending Sort**:
   - **Priority 1**: `Route` (Ascending: A to Z)
   - **Priority 2**: `Bus No.` (Ascending: 0 to 9)
   - **Priority 3**: `Date` (Ascending: Oldest to Newest)
   - **Priority 4**: `Time` (Ascending: Earliest to Latest)
2. **Sequential Re-Numbering of Column A (#)**: Re-number `1` to `N` from first data row to last row with zero gaps.
3. **Formatting Consistency**: Thin borders, Calibri/Arial font (9–10pt), text left-aligned, Date/Time/Bus No./NB-SB centered.

---

## 6. Daily Operational Checklist for Axcel (CISCO Workflow)

| Check Item | Validation Rule |
| :--- | :--- |
| **May Go-Signal Ba?** | Explicit instruction received from Gregor before processing |
| **Tama Ba ang Petsang Ginawa?** | Processed strictly the assigned date range |
| **Nasa Tamang CISCO Masterfile Ba?** | Saved in official `CISCO Out of Route Report\` folder |
| **Vectras Lamang Ba?** | Confirmed Vectras only &mdash; no Cartrack needed |
| **Na-check Ba ang Duplicate?** | Verified target dates were not already present |
| **Lahat Ba ng Units Nakuha?** | 100% bus units flattened without skips |
| **Zone In Ba ang Ginamit?** | Date & Time extracted strictly from `Zone in` |
| **Kumpleto Ba ang Zone Position?** | Exact coordinates populated in Column G |
| **Na-classify Ba ang NB / SB sa Col H?** | Bawat violation may tamang 'NB' (outbound probinsya) o 'SB' (inbound Manila) sa Column H |
| **Nagawa Ba ang 4-Level Sort?** | Sorted strictly by `Route` &rarr; `Bus No.` &rarr; `Date` &rarr; `Time` |
| **Sequential Ba ang Column A (#)?** | Unbroken `1..N` numbering |
