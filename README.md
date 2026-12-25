# Resource Demand & Fulfillment Tracker

A zero-dependency web application (Python 3 + SQLite + modern web UI) for tracking client resource demand, skills-wise fulfillment, and uploaded candidate profiles with native Excel (`.xlsx` / `.csv`) template import and export.

## Features

1. **Home — Demand Summary**
   - Overall demand KPI cards: **Total Requirements**, **Profiles on Hand**, **Customer Evaluation**, **Rejected**, and **Onboarding** (with fulfillment percentage & open gap).
   - Visual stacked pipeline distribution bar.
   - **Skills-Wise Demand & Fulfillment Table** showing:
     - `Skills`
     - `No. of Requirements` (editable inline or via modal)
     - `No. of Profiles on Hand`
     - `Customer Evaluation`
     - `Rejected`
     - `Onboarding`
     - `Fulfillment %` and open gap, plus a totals footer row.
   - Clicking any status count navigates directly to the Profiles Directory filtered by that skill and status.
   - Export summary directly to `.xlsx`.

2. **Profiles Directory (Second Page)**
   - Lists all uploaded candidate profiles with all required columns visible:
     - `Name`
     - `Contact No`
     - `Email`
     - `Skills`
     - `Exp`
     - `Requirement Mapped To`
     - `Status`
   - Inline 1-click Status updates that automatically recalculate the Home Demand Summary.
   - Search, filter by Skill and Status, manual Add/Edit/Delete, and Bulk Status / Bulk Delete actions.

3. **Excel Template Upload & Export**
   - Download the pre-formatted **Excel Template** (`Resource_Profiles_Template.xlsx`) with headers (`Name`, `Contact No`, `Email`, `Skills`, `Exp`, `Requirement Mapped To`, `Status`), a built-in Excel dropdown for `Status`, and an Instructions sheet.
   - Drag-and-drop `.xlsx` or `.csv` upload with live preview, validation notes, and **Append** or **Replace** import modes.
   - Export all profiles to `.xlsx` at any time.

## Quick Start

Double-click **`start.bat`**, or run from PowerShell / Command Prompt:

```powershell
python server.py
```

Then open **http://127.0.0.1:8080** in your browser.

All data is stored locally in `data/tracker.db` (SQLite). No external packages or internet connection required.
