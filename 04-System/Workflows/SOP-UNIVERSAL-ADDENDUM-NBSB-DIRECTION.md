# Universal SOP Addendum: Origin-to-Province Dispatch Direction (NB/SB), Sideways/Curved Roads & Map Toolbar Toggle

> [!IMPORTANT]
> **FLEET SCOPE**: This Universal Addendum applies across **ALL FLEETS**: **BTCI**, **FNLT**, **CISCO**, and **MDL**.  
> **Assigned Reviewer**: **Axcel** (*Operations / Fleet Telematics Reviewer*)  
> **Source Authority**: [SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/ADENDUM%20TO%20ALL/SOP_Universal_Addendum_Origin_Destination_NBSB_Rules_All_Fleets_11192026.docx) (Created/Audited: 2026-11-19)  
> **Core Mandate**: Supersedes visual green-arrow guessing on coastal, curved, or peninsula provincial routes. **Trip Origin & Destination OVERRIDES local road curvature.**

---

## 1. Executive Summary & Core Principle

When evaluating telemetry in Vectras WTrackLite, local geography (peninsulas, bays, mountain bypasses, spur roads) can cause a highway to temporarily curve southward, eastward, or westward even while the bus is fundamentally traveling on an outward provincial route.

```mermaid
flowchart TD
    A["Vehicle Ping Detected on Map"] --> B{"Where did the bus originate?"}
    B -- "Departing Metro Manila (Cubao, Avenida, Pasay, Caloocan) -> Province" --> C["AUTOMATIC NORTHBOUND ('NB')<br/>(Overrides local southward curves/peninsulas)"]
    B -- "Returning from Province -> Metro Manila (Inbound)" --> D["AUTOMATIC SOUTHBOUND ('SB')<br/>(Overrides local sideways/diagonal stretches)"]
```

### The Iron Law of Fleet Direction
1. **Outbound from Metro Manila to Province** = **ALWAYS `NB`** (Northbound).
2. **Inbound from Province to Metro Manila** = **ALWAYS `SB`** (Southbound).

---

## 2. Rule 01: Cubao / Manila to Province Dispatch = Automatic Northbound (`NB`)

Whenever a bus unit originates from Metro Manila (Cubao, Avenida, Pasay, Caloocan, etc.) and is traveling outward toward **ANY provincial destination**:
- Bataan / Mariveles / Balanga
- Pampanga / San Fernando / Dau / Mabalacat
- Tarlac / Capas / Gerona
- Pangasinan / Alaminos / Dagupan / San Carlos
- Nueva Ecija / Cabanatuan / San Jose
- La Union / San Fernando / Agoo
- Ilocos Sur / Ilocos Norte (Vigan, Laoag)
- Nueva Vizcaya / Isabela / Quirino (Maddela)
- Baguio / Benguet

> [!CAUTION]
> The trip **MUST ALWAYS** be classified as **`NB` (Northbound)**—even if a local curve, coastal stretch, or peninsula highway makes the green arrow/triangle point downward or diagonally on the map.

### Audit Correction Case: BTCI Bus 119 (Nov 14, 2026 @ 11:06 PM – 11:25 PM)
- **Unit & Route**: BTCI Bus 119 (*'Mariveles 119 - New'*) &mdash; Departed Cubao/Manila heading to Mariveles, Bataan.
- **Recorded Entry (Incorrect)**: `SB` (Southbound) &larr; *Error caused by green triangle pointing down.*
- **Actual Verified Route (Correct)**: **`NB` (Northbound)**
- **Why the Confusion Happened**:
  - At 11:25:04 PM along Roman Superhighway (Lucanin, Mariveles, Bataan), the Bataan peninsula curves geographically southward toward the southern tip of Mariveles.
  - This caused the green triangle on Vectras (Angle: 193°) to point downward.
- **Mandatory Ruling**:
  - Because the bus originated in Cubao/Manila and was traveling outward to Mariveles, Bataan, the trip is **AUTOMATICALLY `NB`**.
  - Conversely, only when a bus travels from Mariveles back toward Manila is it classified as `SB`.

---

## 3. Rule 02: Tracing Blue Lines on the Speed Graph for Sideways / Curved Roads

Whenever a bus trajectory runs sideways (*pagilid*) or curves sharply so that a single static point does not clearly show whether the bus is heading away from Manila or returning to Manila, **never guess from a single point**:

1. **Navigate to the Blue Velocity Curve (Speed Graph)**:
   - Click a point **slightly BEFORE** the peak timestamp on the blue graph line.
   - Click the **peak timestamp**.
   - Click a point **slightly AFTER** the peak timestamp.
2. **Observe Progression Direction on the Map**:
   - **Outbound (Departing Manila &rarr; Province)**: Progressing further along the provincial highway (even dipping into a peninsula or curved spur) &rarr; **`NB`**.
   - **Inbound (Returning Province &rarr; Manila)**: Progressing inward toward Bulacan, Caloocan, Quezon City, Avenida, Cubao, or Pasay &rarr; **`SB`**.
   - *Case Study Example*: **Bus 8119** on Nov 11 @ 12:09 PM at Tabang Spur Road, Guiguinto runs diagonally toward NLEX / Manila terminal &rarr; Correctly classified as **`SB`**.

---

## 4. Rule 03: Mandatory Map Toolbar Setting &mdash; Keep Live Objects Icon OFF (Gray)

Before auditing any unit across BTCI, FNLT, CISCO, or MDL in Vectras WTrackLite:
- Locate the vertical toolbar on the left side of the map (directly below the `+` and `-` zoom buttons).
- Verify the **Live Objects / Arrow Toggle Icon** is turned **OFF (GRAY / LIGHT)**.

| Icon State | Appearance | System Meaning | Operational Rule |
| :---: | :---: | :---: | :--- |
| **Dark Black** | Solid Black Fill | **ON (WRONG)** | Displays all other moving fleet vehicles on the map, causing extreme visual confusion with the audited unit. **Must be turned OFF.** |
| **Gray / Light** | Light Gray Fill | **OFF (CORRECT)** | Removes extraneous vehicles. Leaves **ONLY** your selected unit's red trajectory and green directional arrow visible. |

---

## 5. Quick Decision Cheat Sheet for Axcel

| # | Condition / Scenario | Direction Entry | Rule Basis |
| :---: | :--- | :---: | :--- |
| **1** | **Cubao / Manila &rarr; Province (Outbound)** | **`NB`** | Always `NB` regardless of green arrow pointing downward on curves/peninsulas (e.g. Mariveles, Bataan). |
| **2** | **Province &rarr; Cubao / Manila (Inbound)** | **`SB`** | Always `SB` regardless of diagonal/sideways road angles. |
| **3** | **Sideways / Curved Highway (Pagilid)** | *Trace Progression* | Click before, peak, and after on blue speed graph line; zoom out to see full red route line. |
| **4** | **Map Toolbar Setting** | **GRAY (OFF)** | Icon below `-` zoom button must always be gray/light before reviewing trips. |

---

## 6. Cross-Fleet Application Matrix

### A. Overspeeding (OS) Workbooks
| Fleet | Applicable Workbooks | Target Columns | Addendum Integration |
| :---: | :--- | :---: | :--- |
| **BTCI** | `BTCI OS Report from [Date Range].xlsx` | Column K (`Way NB/SB`) | Populated on yellow-highlighted peak speed rows; follow Mariveles/Bataan outbound `NB` rule. |
| **FNLT** | `FNLT OS Report from [Date Range].xlsx` | Column K (`Way NB/SB`) | Populated on yellow-highlighted peak speed rows; Northern Luzon outbound `NB` rule. |
| **CISCO** | `SQBLI & LCTI OS_[Date Range].xlsx` | Telematics Verification | Applied when verifying travel directions on outbound/inbound routes. |
| **MDL** | `MDL OS Report from [Date Range].xlsx` | Column M (`NB/SB`) | Directly governs Ilocos/Laoag outbound `NB` vs Manila inbound `SB` and checkpoint D1/D2 correlation. |

### B. Out-of-Route (OFR) Workbooks (Universal Addendum Effective 2026-11-24)
*Authority*: [Universal_Addendum_OFR_NB_SB_Classification.docx](file:///C:/Gregor%20File/GPS%20TEAM%20WHEREABOUTS/AI%20Works/Task%20Instructions/CISCO%20OUT%20OF%20ROUTE/Universal_Addendum_OFR_NB_SB_Classification.docx)

| Bus Group / Fleet | GPS Provider | Summary Sheet | Target Column para sa NB / SB |
| :--- | :--- | :--- | :--- |
| **Five Star (FS)** | Cartrack | `[Month] Car Summ` | **Column G** (`NB / SB`) &mdash; walang Address column |
| **Five Star (FS)** | Vectras | `[Month] Vec Summ` | **Column H** (`NB / SB`) &mdash; kasunod ng Zone Position sa Col G |
| **CISCO** | Vectras Only | `[Month] Vec Summ` / `[Month]` | **Column H** (`NB / SB`) &mdash; kasunod ng Zone Position sa Col G |
| **Other Fleets (FNLT, BTCI, MDL)** | Vectras / Cartrack | Active Monthly Summary Sheet | **Column H** (kung may Address/Position) / **Column G** (kung wala) |
