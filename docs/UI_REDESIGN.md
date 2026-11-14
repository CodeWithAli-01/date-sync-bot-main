# Reporting workspace layout update

This application supports field-reporting teams preparing six kinds of Excel
reports. The main task is to choose a tool, attach sources, generate a workbook,
then review or export it. The update prioritizes faster tool discovery, readable
upload grids, and direct access to help on desktop and phones.

## Layout decisions

The home page no longer includes the "From field activity to clear decisions"
banner. Help & support is a visible button next to Create daily report.

Desktop uses a floating navigation panel, four independent metric tiles, a
three-column report grid, and a recent-reports / matching-details row. Tablet
layouts reduce columns. Phone layouts use compact horizontal report cards.
Container queries respond to available workspace width and enlarged text.

Report pages use an automatic input grid with a minimum readable card width.
Status and instructions sit underneath on regular screens and beside the
workbench only on wide screens. Upload steps and selected-file states stay clear.

The large matching ring has been replaced with a percentage, progress track and
two labeled row counts. Empty, loading and failed-history states remain distinct.

```text
Desktop
+----------------+-----------------------------------------+
| Navigation     | Heading          Help / Create report   |
|                | Metric   Metric   Metric   Metric       |
| Six tools      | Report tool   Report tool   Report tool |
|                | Report tool   Report tool   Report tool |
| History        |                                         |
| Help           | Recent reports      Matching details    |
| Account        |                                         |
+----------------+-----------------------------------------+

Phone
+----------------------------------+
| Brand                    Menu    |
| Heading                          |
| Help / Create report             |
| Metric           Metric          |
| Metric           Metric          |
| Compact report rows              |
| Recent reports / Matching        |
+----------------------------------+
```

## Visual system and states

The existing slate-and-teal tokens are retained: background #f5f7fa, white
surfaces, text #172b42, primary #087f8c, success #15734b, and error #c13645.
System typography avoids an extra font download. Shared spacing, aligned card
footers, 14 px radii, and restrained borders establish the hierarchy.

The report grid is the main visual focus. The decorative home banner is removed.
Dark mode, custom accent colors, visible keyboard focus, minimum touch targets,
and reduced-motion preferences remain supported.

| Area | Covered states |
| --- | --- |
| Home | Empty, populated, loading, history failure and retry |
| Reports | Missing sources, selected files, long names, removal, processing |
| Navigation | Desktop, mobile disclosure, Escape, skip link |
| Appearance | Light, dark, phone/tablet/desktop, 200% text size |
| Help | Home button opens the existing support page |
| Scrolling | Native and Radix bars hidden; scrolling remains enabled |

Scrollbar appearance is hidden globally with Firefox and WebKit rules and a
shared Radix scrollbar marker. Overflow settings stay enabled so wheel, keyboard,
touch, and wide-table scrolling continue working.

## Main files

- src/components/workspace-design.tsx: home layout, cards, matching details,
  support button, workspace shell.
- src/styles.css: responsive grids, floating sidebar, spacing, scrollbars.
- src/components/report-upload-card.tsx: improved step and upload presentation.
- src/routes/index.tsx and src/components/avg-per-day-report.tsx: reporting grids.
- src/components/ui/scroll-area.tsx: shared custom-scrollbar marker.

## Verification

Temporary screenshots and results are excluded from Git. Browser verification uses
mocked account/backend data and checks the home support action, removed banner,
scrolling behavior, uploads, navigation, history failures, loading, themes,
375/768/1280 px layouts, a 320 px dashboard, and 200% text size.

TypeScript, production build, and lint checks are run for the changes. The
formatting rule is disabled for the existing legacy route formatting. Existing
build warnings about dependency deprecations and spreadsheet bundle size remain.
