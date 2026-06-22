# Wellness Calculator Suite

## Project overview

This folder contains a related set of pediatric KM / wellness scripts stored under `welness calculator/wellness calculator/`:

- `KM_Eligibility_Engine.gs`
- `KM_Calling_System.gs`
- `KM_Report_2025.gs`

Together they cover live KM eligibility, outreach calling workflows, and a historical 2025 eligibility report.

## Business purpose

The suite helps pediatric operations teams identify due wellness visits, validate future bookings, prioritize outreach, and audit historical KM eligibility.

## Features

### KM Eligibility Engine

- Reads `Encounter Export`
- Builds `KM Eligibility Report`
- Calculates current due KM, missed KMs, eligibility dates, fluoride logic, future appointment validity, home phone, and registry status
- Includes test harness and single-patient validation utilities

### KM Calling System

- Reads `KM Eligibility Report`
- Builds `KM Dues Calling`, `Calling Dashboard`, `Calling Archive`, and `Call Activity Log`
- Preserves manual outreach columns across refreshes
- Adds priority filtering and dashboard views
- Logs call-status changes

### Historical 2025 Report

- Builds `2025 KM Eligibility Report`
- Finds patients with 2025 activity and their last completed KM in 2024
- Calculates the next milestone and KM-window status for the historical review

## Configuration and setup

Core source sheets:

- `Encounter Export`
- `Registry` (used by the live eligibility engine)

Generated sheets:

- `KM Eligibility Report`
- `KM Dues Calling`
- `Calling Dashboard`
- `Calling Archive`
- `Call Activity Log`
- `2025 KM Eligibility Report`

Notable configuration:

| Script | Key | Purpose |
|---|---|---|
| `KM_Eligibility_Engine.gs` | `SOURCE_SHEET_NAME` | Encounter source |
| `KM_Eligibility_Engine.gs` | `REGISTRY_SHEET_NAME` | Registry source |
| `KM_Calling_System.gs` | `SOURCE_SPREADSHEET_ID` | Optional external source spreadsheet for eligibility data |
| `KM_Report_2025.gs` | `REPORT_YEAR` / `PREV_YEAR` | Historical analysis year settings |

## Triggers used

- `KM_Eligibility_Engine.gs`: `onOpen()` simple trigger
- `KM_Calling_System.gs`: `onOpen()` and `onEdit(e)` simple triggers
- `KM_Report_2025.gs`: its own `onOpen()` that adds the historical menu and assumes eligibility-engine functions are present

## External APIs and services

- `SpreadsheetApp`
- `LockService`
- `Logger`
- Optional `SpreadsheetApp.openById(...)` in `KM_Calling_System.gs` when reading eligibility data from another spreadsheet

No HTTP APIs are used.

## Important functions and workflows

- `main()`: runs the live KM eligibility engine
- `loadRegistryAccounts(...)`: loads active-account and home-phone lookups
- `buildPatientSummary(...)`: creates each live report row
- `refreshCallingData()`: rebuilds the outreach queue
- `showDashboard()`: refreshes the calling dashboard
- `build2025KMEligibilityReport()`: generates the historical 2025 report

## Input and output details

Inputs:

- encounter rows from `Encounter Export`
- registry rows for active-account and phone validation
- optional external eligibility spreadsheet for the calling system

Outputs:

- patient-level live eligibility report
- outreach queue and dashboard
- activity log
- historical 2025 eligibility report

## Dependencies

- Native Google Apps Script services only.

## Known limitations

- The suite currently contains multiple `onOpen()` definitions, so deployment needs a deliberate choice:
  - combine scripts carefully and reconcile duplicate triggers/menus, or
  - deploy the calling system separately from the eligibility engine/historical report
- `KM_Calling_System.gs` can read from another spreadsheet, but that spreadsheet ID must remain valid.
- `KM_Report_2025.gs` is year-specific and requires code updates when the reporting window changes.
