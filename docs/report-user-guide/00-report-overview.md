# Report Intelligence Overview

## Purpose

This module documents report logic and the unified click-to-open `i` drawer content used across all leadership reports.

## Source Of Truth

- Code logic is authoritative where older markdown differs.
- `window.reportInfoCatalog` is the normalized frontend contract for drawer content.
- All `i` interactions use right-side drawer behavior (click based).

## Drawer Contract

Each info item contains:

- `id`
- `label`
- `report`
- `ui_targets`
- `definition`
- `formula`
- `ingredients`
- `business_validations`
- `field_linkages`
- `cross_report_linkages`
- `data_sources`
- `leadership_interpretation`

## Screen Docs

- `docs/report-user-guide/screens/00-introduction-epr-tool.md`
- `docs/report-user-guide/screens/01-assignee-hours-report.md`
- `docs/report-user-guide/screens/02-dashboard-report.md`
- `docs/report-user-guide/screens/03-employee-performance-report.md`
- `docs/report-user-guide/screens/04-gantt-chart-report.md`
- `docs/report-user-guide/screens/05-ipp-meeting-dashboard.md`
- `docs/report-user-guide/screens/06-leaves-planned-calendar.md`
- `docs/report-user-guide/screens/07-missed-entries-report.md`
- `docs/report-user-guide/screens/08-nested-view-report.md`
- `docs/report-user-guide/screens/09-phase-rmi-gantt-report.md`
- `docs/report-user-guide/screens/10-rlt-leave-report.md`
- `docs/report-user-guide/screens/11-rnd-data-story-report.md`
- `docs/report-user-guide/screens/12-epics-planner-tk-estimates.md`
- `docs/report-user-guide/screens/13-rmi-jira-gantt-report.md`
- `docs/report-user-guide/screens/14-monthly-epic-plan-progress-report.md`
- `docs/report-user-guide/screens/15-epic-explorer-report.md`
- `docs/report-user-guide/screens/17-my-day.md` — personal home page (`/my_day.html`, the `/` redirect target): today's hours, gaps, streak, tasks with Quick log, week, epics, upcoming leave.

## Colossal Refresh storage replacement

The admin Colossal Refresh page offers **Replace previous fetched Jira data and reclaim
disk space** for complete Full Refresh (checked by default). After a successful build,
older canonical Jira snapshots and their derived data are removed, then SQLite compaction
is attempted. Capacity settings and manually maintained plans remain. Reports use the
newly promoted snapshot; a failed or canceled build retains the previous snapshot.
Unchecked runs retain history. Smart Refresh and standalone Fetch ignore this option.
The result shows reclaimed space or a maintenance warning if compaction cannot finish.

Dependent implementation: `report_server.py`, `canonical_storage.py`, and canonical
report readers. See [canonical refresh maintenance](../../CANONICAL_COLOSSAL_FETCH_IMPLEMENTATION_PLAN.md#full-refresh-snapshot-replacement-and-disk-reclamation)
for data flow, preserved tables, temporary disk-space requirements, and testing.

Team Worklog Hours provides an employee-by-date matrix of counted Jira worklogs and RLT leave. See [Team Worklog Hours](screens/19-team-worklog-hours.md).

The **R&D Release Review** report brings together feature briefs and individual demos by product. Its timeline filters by recorded dates, and the achievements film is available above the feature inventory. See [R&D Release Review](../../RD_RELEASE_REVIEW.md).
