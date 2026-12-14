# Changelog

Notable changes to the Master Table visual, newest first.

## 1.0.0.0

- First Microsoft Marketplace release. Partner Center does not accept a version that starts with 0, so the version moves to 1.0.0.0. The code is the same as 0.9.20.100.

## 0.9.20.100

- Before Power BI sends the first data, the table area says "Waiting for data from the model" instead of staying empty. On a 50-million-row model the first data took 20 seconds.

## 0.9.20.99

- Screen readers read the row reached with the arrow keys ("Order ID SO-10002, Order Date 02 Jan 2024, ..."), and a group header by its label. Narrator on Power BI Desktop used to say only "row".

## 0.9.20.98

- A date format with a single day letter ("dddd, d mmmm yyyy") showed %3 instead of 3 in Power BI Desktop; the % that .NET puts before a lone letter is no longer printed.

## 0.9.20.97

- Month and weekday names in date formats follow the Power BI language, as the native table does (Thai: "dd mmm yyyy" shows 03 ม.ค. 2024).

## 0.9.20.96

- Dates and times follow a custom format string from the model, as the native table shows them: "dd mmm yyyy" shows 03 Jan 2024, "mmmm yyyy" shows January 2024, "hh:nn:ss AM/PM" shows 02:05:09 PM (they always showed dd/mm/yyyy). Named formats such as Short Date and Long Date, which depend on the report language, still show dd/mm/yyyy.

## 0.9.20.95

- A percent sign in a measure format is printed where the format string puts it, as the native table does: "0.00 %" shows 90.00 % and "% 0.00" shows % 90.00 (they used to show 90.00% followed by a space, and a space followed by 90.00%).

## 0.9.20.94

- Sorting all data in the model waits up to about 60 seconds for the model to answer before the status bar warns (it was about 30). A 50-million-row model on Premium Per User took about 23 seconds to sort, so larger models showed the warning while the model was still sorting.

## 0.9.20.93

Fixes from the same review and from Power BI Desktop runs on DirectQuery, composite and RLS models:
- While a model query is still running (DirectQuery can take minutes) and Rows fields are bound, the table says "Waiting for data from the model" instead of showing the "Drag columns into Rows" start page.
- The same measure in Values and in Totals stays a value column (it used to vanish, and the Total row showed one row's value under another column).
- Column widths make room for the Total row, so a long total is not cut off when every row value is short.
- A row selection that a bookmark applies while a new data set is still loading is drawn once loading finishes (it used to be lost).
- Column filters built by unticking values (exclude mode) on incomplete data are sent to the page as "not in" the unticked values, instead of "in" only the loaded values, which emptied other visuals of values not loaded yet.
- Over about 600,000 rows the scroll range is compressed so the last rows can still be reached (browsers cap an element's height).
- Rows loaded in segments keep each row's dynamic format string when segments are joined; a renamed field or a changed model format shows on data that is kept; new measure values with the same rows are not mistaken for the previous update.
- A remembered date-time filter value is rebuilt at the same clock time on daylight saving change days.
- Rows already loaded count toward the row cap after a segment join, so loading stops at the cap.
- Two page messages are joined with a wide space instead of " , ".

## 0.9.20.92

Fixes found by a line-by-line review of the source before submission:
- Whole-data totals from the Totals field stay under their own column after value columns are dragged into another order (they used to follow the position). The total row is no longer redrawn on every update.
- Two value columns with the same name and different aggregations (Sum of X, Average of X) no longer share one total: the aggregation word decides, and an ambiguous total is left out rather than guessed by position.
- Sort ascending or descending from the column menu asks the model to sort the whole data when the data is incomplete, the same as clicking the header (it used to sort only the loaded rows).
- A custom order works on a column the model is already sorting.
- Shortcuts keep the dragged column order.
- Export CSV contains the columns on screen: columns hidden with Hide this column and color-source columns of "from" rules are left out. Date-time values keep their time (dd/mm/yyyy HH:mm).
- Export while rows load on scroll: when Power BI refuses to load more (data cap), the loaded rows are exported at once instead of waiting, and no download starts later on its own.
- Whole-table search finds values by the text a dynamic format string shows on each row.
- Every update ends with renderingFinished or renderingFailed even when the error thrown inside cannot be turned into text.
- A saved state with bad entries (for example a null sort) loads its valid parts instead of stopping the update.
- Format strings with more than 20 decimals are capped at 20 instead of throwing.
- Typing in the search box after removing every Rows field no longer throws.
- A failed download shows "Cannot export" instead of leaving "Exporting" on screen.
- Thai total names without spaces ("ยอดขายรวม", "รวมกำไร") pair with their value column.
- Color rules: three-digit colors (#fff) work in a scale; words such as "constructor" are not taken as color names; a text condition on the word "from" (Status: from red) works as before .91.

## 0.9.20.91

- Color from a field (like conditional formatting Format style: Field value): a rule `<column>: [text] from <color column>` (Thai `สีจาก`) colors each row with the color written in another column of the same row, e.g. a measure that returns "#D64550" or "Green". Accepts #RGB, #RRGGBB, #RRGGBBAA, CSS color names, rgb() and rgba(); a row whose value is not a color falls through to the next rule. The color column is not shown as a table column while a rule uses it. Conditional colors (column menu) lists every column whose values are all colors as a one-click choice. The total row is not colored by these rules (a color measure has no total value in the table).

## 0.9.20.86 to 0.9.20.90
- The first line of the diagnostic log (::diag) shows the visual version, so a test on a device can confirm which build the host loaded (the Power BI mobile app kept a cached build for one reopen).
- Tried a touch long press (.87) and a double tap (.88, .89) to open the Power BI menu in the mobile app. The app keeps a held finger for its own tooltip and does not draw the menu a custom visual asks for, so the code was removed in .90 (touch behaves as before).

## 0.9.20.85
- Color scale by value in the color rules, like the gradient of the Power BI table: "<column>: scale <low> [<middle>] <high>" (also "gradient" or "ไล่สี", add "text" to color the text). The lowest value takes the first color, the highest the last, rows between in proportion. The column's conditional colors menu offers three ready-made scales for numeric columns. A scaled column does not list its colors for sort or filter by color.
- Color rules can color the total row, like Apply to: Values and totals of the Power BI table: add "totals" (or "รวม") before the color, or tick "Also color the total row" in the column's conditional colors menu. Without it the total row stays plain, as before. A text-column rule whose search word is exactly "total", "totals" or "รวม" right before the color now reads it as this keyword.

## 0.9.20.84
- Screen readers read each column header as its name only (the resize tooltip and the menu button's label were read as part of every header), and the sorted column says ascending or descending (aria-sort).

## 0.9.20.83
- With "Filter the whole page" on, filters typed in the table are no longer remembered in the browser. Power BI does not hand a page filter back when the report is reopened or after Reset to default, so the table stayed filtered while the rest of the page was not. Column order, widths, hidden columns, sorts and color rules are still remembered.

## 0.9.20.82
- Number formats match the Power BI table in three more cases, checked side by side on the Service: commas at the end of the integer part divide by 1,000 (#,0, shows 714,269; #,0,, shows 714; #,0,.00 shows 714,268.51); commas after the decimal digits are printed (#,0.0,"K" shows 714,268,513.9,K); scientific formats work (0.00E+00 shows 7.14E+08, 0.00E-00 shows 7.14E08).

## 0.9.20.81
- Measures with a dynamic format string (a measure format expression or a calculation group item) now show their formatted value, e.g. 10.0% instead of 0.1. The host sends one extra unnamed column after every measure that holds each row's format string; it used to appear as an empty-named column of format text, and clicking a row failed with "Cannot send the filter to the page". The format column is now read as the measure's per-row format and is no longer shown. Totals use the shared row format, else the column format, else the most common row format. Search across the table matches the formatted text.

## 0.9.20.80
- The first mouse click on a row selects it. The table box took focus on mousedown and its keyboard-focus handler redrew every row, so the row under the pointer was replaced and the browser sent no click (seen on Power BI Service: the first click did nothing, the second one selected). Focus that arrives while a mouse or touch press is held down no longer redraws; Tab still puts the keyboard row on the first row, also right after a click elsewhere in the visual
- Source link: pbiviz.json gitHubUrl points to the public repository

## 0.9.20.78
- destroy(): when Power BI removes the visual, pending timers are cancelled so the removed visual and its rows are freed at once (the rendering watchdog held them for 15 s); a view change still waiting to be saved is saved immediately

## 0.9.20.77
- Wide tables (more than 60 columns) draw only the columns on screen, plus frozen ones and a few either side; spacer cells stand in for the rest. Measured before: 300 columns took 70 ms per scroll step and 2,000 columns 3.9 s per sort
- Total row and group headers with more than 1,000 text columns: the label no longer pushes the totals under the wrong columns (a cell spans at most 1,000 columns)

## 0.9.20.76
- The sort level number comes back on the button when the header has room for it (measured: name, wider padding and button), otherwise only the tooltip and the spoken label say it

## 0.9.20.75
- A sorted header now really gets its wider right padding (the class was set before the button joined the header, so it never applied): the name keeps clear of the chevron and arrow

## 0.9.20.74
- The sort level number left the header button (it widened the button over short names such as Qty); the tooltip and the spoken label say the level, for example sorted ascending (sort level 2 of 2)

## 0.9.20.73
- Header icons share one thin stroke (the funnel's); every column reserves room for the chevron plus the sort arrow, so a sorted short name no longer touches the button

## 0.9.20.72
- Header icons are one thin-line family like Excel: the chevron (or the funnel when filtered) always marks the menu, and a sorted column adds an arrow with a stem (with its level when sorting by several columns); the solid ▲ next to a thin chevron read like two sort directions

## 0.9.20.71
- Header menu button easier to see and tap: a drawn chevron about 8 px wide replaces the 4 px ▾ character, the sort arrow is larger, and an invisible tap area of about 24 px surrounds the icon (the column resize handle keeps its edge)

## 0.9.20.70
- Back to report layout is renamed Reset table (Thai: รีเซ็ตตาราง) with a tooltip that lists what it clears

## 0.9.20.69
- The Select all line's text button is named Invert selection (Thai: เลือกตรงข้าม); the earlier Thai name read like moving the ticks

## 0.9.20.68
- Tick menu like Excel: one search box; several values separated by , ; or pasted lines list and tick exactly those values (a value that itself holds a comma still searches as one); the separate paste box and its button row are gone
- Clear filter from <column> is a menu item, shown only while that column filters
- Invert selection moved onto the Select all line as a quiet text button; the footer keeps Cancel and OK only

## 0.9.20.67
- Same as 0.9.20.66 with the column drag setup restored (a comment had swallowed the rest of its line in 0.9.20.66, which was never released)

## 0.9.20.66
- One header button like Excel: the sort arrow (with its level) sits inside the menu button; funnel and arrow together when sorted and filtered; screen readers hear the sort direction
- Clear filters (n) button in the toolbar while any of MT's own filters is on (boxes under the headers, ticks, color, table search); report and page filters stay
- Dragging a column header no longer drops its name into a search box (seen on a phone): the drag carries a private type and text boxes refuse the drop
- Shortcuts: at most 12; a full list refuses a new name with a message instead of silently replacing the oldest
- Clear (x) button of search boxes drawn in the header icon tone on every device (Android drew it blue)
- Tick list counts without the "+" mark; the note above the list says where the counts come from
- Download message mentions the mobile app; the total row covers its bottom edge too (a phone showed a colored line under it)

## 0.9.20.65
- No thin colored line at the edges of total-row cells on a scaled page (Service fit to page): rows scrolling under the sticky total row no longer show through the cell seams

## 0.9.20.64
- Column search hints always fit their box: a narrow column shows a shorter example (or none) instead of a clipped one; the full syntax stays in the tooltip

## 0.9.20.63
- The funnel appears the moment text is typed in a column search box (it used to wait for the next full redraw)

## 0.9.20.62
- Status no longer stays on "asking the model to filter" when the model returns the same rows (for example a column search that matches nothing); found on Desktop with Import 10M and DirectQuery 100M

## 0.9.20.61
- Roll up per value column in Format > Totals (Auto, Sum, Min, Max, None) for group headers and the total row: a DAX measure the author knows is additive can show its sums; Auto keeps the old behavior

## 0.9.20.60
- Conditional colors stay readable on any theme: a painted cell gets black or white text, whichever reads on the fill; a text color too faint on the theme background is lifted toward the theme text
- On a dark theme the palette fills are drawn as muted dark tints (same rule, no change in the report); swatches in the helper show what the cells will look like

## 0.9.20.59
- Color rule helper: six colors (red, orange, yellow, green, blue, gray) as soft fills for backgrounds and deep tones for text, all readable; Other color… with a color picker and a code box; colors already used come back as swatches. Saved rules keep their colors

## 0.9.20.58
- The row focus ring shows only after a key is pressed (a mouse click hides it) and uses the text color instead of blue; the column search box outline too. High Contrast keeps its ring

## 0.9.20.57
- A filtered column shows a thin funnel instead of the menu triangle (ticks, its search box, or filter by color); the tooltip and screen reader say it is filtered
- Header icons (menu triangle, funnel, sort arrow) share one tone mixed from the theme text

## 0.9.20.56
- Light text per column in Format > Column headers: a light header (weight 500, paler) marks columns that were added, source columns stay bold

## 0.9.20.55
- Custom order in the column menu: put a text column's values in the order you want (Open, Waiting, Closed); it sorts in that order, as the next level when other columns are sorted, also orders groups, and is saved with the report and with shortcuts

## 0.9.20.54
- Font choice in the Grid card: Segoe UI (default, like Power BI) or Sarabun, embedded (SIL Open Font License 1.1) so Thai looks the same on every device; widths are measured again once the font has loaded
- Marks that stay on screen use the table text color instead of blue: sort arrow, filtered column button, filter chips, column search boxes with text, the primary button in menus. Focus outlines, selected rows and drag guides stay blue

## 0.9.20.53
- One text size drives the whole table: the header menu button, sort arrow, column search boxes and header padding scale with it and stay centered; headers are measured bold so they are not cut off at large sizes
- Toolbar text follows the text size within 11 to 15 px
- The saved views button is renamed Shortcuts

## 0.9.20.52
- The "Total" label uses the header text color; total numbers stay bold black (author-set header colors keep the old look)

## 0.9.20.51
- Style presets cut to three: Default, Minimal (no row lines, airier rows), Alternating rows (faint banding); Bold header and Condensed retired, a saved retired key draws as Default
- Header text uses the house header gray mixed from the theme text; header, total and frozen-column lines are mixed from the text and background colors, so they stay faint on dark themes

## 0.9.20.50
- Checkboxes follow the table text color (black by default) instead of the browser blue

## 0.9.20.49
- A dark preset header no longer darkens the search row and the total row; the total row is always bold and follows the header colors only when the author set them

## 0.9.20.48
- Style presets: a preset chosen in the Format pane beats the report theme colors

## 0.9.20.47
- Style presets card at the top of the Format pane (Default, Minimal, Bold header, Alternating rows, Condensed); a preset fills only what the author has not set

## 0.9.20.46
- Visual API 5.11.2 and powerbi-visuals-tools 7.2.2; npm audit reports no vulnerabilities

## 0.9.20.45
- Group by starts with every group collapsed (summary rows only); Expand all opens every level and the caret opens one group

## 0.9.20.44
- Applying a pasted list on a column with a million distinct values is about twice as fast again: case matching no longer lowercases the whole column when every pasted value matches exactly
- Field well names (Rows, Values, Totals) and the color slices are English with translation keys, so they follow the Power BI language
- True and false values follow the Power BI language instead of always showing Thai
- Built-in fallback text is English (matches en-US), so any locale without a translation shows English
- Source comments are English throughout, including the shared kit helpers

## 0.9.20.43
- Format pane switch Toolbar > Clear all column filters clears column searches, search box and color filter, then turns itself off
- Diagnostic update line reports whether the host returned the self filter (sf=)
- Display name Master Table, author Petch Craft, support link to the public support site

## 0.9.20.42
- Color filter and color sort re-evaluate when color rules change
- Added filter and sort by color in the column menu and the color rules chips
- Color pick (ColorPick) to filter or sort by cell or font color

## 0.9.20.41
- Web URL columns render as clickable links that do not select the row
- Columns with the Web URL data category are flagged (url) so they can render as links

## 0.9.20.39
- Search status distinguishes not found from found in several columns
- A page filter with no matching rows is still sent so other visuals go empty
- chain.ts: guard against rows of different result sets being mixed when the whole data set is loaded in one go (keep / fix / host decision)
- chain.ts: a set that differs from row 0 is treated as a new set, so a re-sorted set is never appended to the old one
- chain.ts: "acc" mode for segments accumulated by the visual itself
- segacc.ts: incremental accumulator for fetchMoreData(false), keeps its own copies of the rows
- segacc.ts: equal strings are interned per column to cut memory, and interning stops past a distinct-value limit
- selhost.ts: key lookup no longer computes the expensive selector, and the row index is built lazily
- settings.ts: Format pane with grid, header, values, data bars, toolbar, totals and conditional formatting cards
- settings.ts: conditional-format colors can be shown as a dot before the number
- settings.ts: in-cell data bars for numeric columns (off by default)
- settings.ts: option to require a column filter before any data is requested (very large data)
- settings.ts: row cap for rows the visual requests by itself (default 300,000, 0 = Power BI limit)
- settings.ts: load more rows when scrolling near the end, and an option to load past the 100 MB limit
- settings.ts: fx button removed because the table mapping does not deliver per-row rule results
- tableview.ts: table mapping data is converted to the categorical shape so applyCustomSort can sort the whole data
- tableview.ts: single row-by-row pass, and only new rows are converted when the host appends segments
- tableview.ts: diagnostic counters for per-cell objects sent by the host
- tableview.ts: totals role columns are split from value columns
- tableview.ts: totals are matched to value columns by name before falling back to position
- tableview.ts: a visual-calculation total in the Values well is promoted to a total when its name and values qualify
- jsonfilter.ts: page-wide filters and row clicks through applyJsonFilter
- jsonfilter.ts: per-column search boxes sent as AdvancedFilter conditions when they match the table exactly
- jsonfilter.ts: text search supports exact (=word) and prefix (word*) matching
- jsonfilter.ts: a table with no matching rows now blanks the whole page instead of dropping the filter
- jsonfilter.ts: the host's In rewrite of "=word" is recognized as our own filter and keeps the search box text
- jsonfilter.ts: blank values are handled consistently with Power BI (blank compared as 0) by adding IsNotBlank
- jsonfilter.ts: unticked values are sent as a NotIn exclusion set
- jsonfilter.ts: date ranges are sent as local midnights in UTC and read back as dd/mm/yyyy ranges
- jsonfilter.ts: big-data mode sends search boxes and tick filters to the model through general.selfFilter
- jsonfilter.ts: ticked values missing from the loaded rows are sent as raw values of any type
- jsonfilter.ts: whole-table search routed to a single text column when the data is incomplete
- jsonfilter.ts: filter-before-show mode answers 0 rows until a filter exists
- visual.less: column width drag handle, data bars, saved-view row, column drag, load more button, color rules panel, search row under headers
- visual.less: Windows High Contrast and theme-aware secondary colors, keyboard focus border, thick border for color-rule cells
- visual.less: Web URL data category and sort/filter by color styles

## 0.9.20.38
- Stale saved state is detected without a time window

## 0.9.20.37
- Bookmark views replace the visual's own selfFilter; bookmark state is no longer discarded as stale once the host returned the latest version

## 0.9.20.35
- First chunk size tracked separately from lazyN; search box focus and cursor survive a header rebuild

## 0.9.20.34
- The load cap is a hard maximum; chunks that would exceed it are not requested
- Row cap is a hard maximum: the next chunk is requested only if the total stays within the cap

## 0.9.20.30
- Search input starting with :: is treated as a command, not a search term
- Text search supports =term (whole value) and term* (starts with), which are far cheaper than Contains on DirectQuery

## 0.9.20.29
- Accumulated data is detected as changed when the row count grows

## 0.9.20.28
- Page-open time is split into code load and data wait
- Status shows when the model is sorting all data

## 0.9.20.26
- Over the 100 MB cap, chunks are accumulated by the visual (SegAcc) and only values are kept

## 0.9.20.25
- Local storage typing fixed (remove returns void)

## 0.9.20.24
- Totals from visual calculations are tracked by name

## 0.9.20.23
- Restores issued by the visual bypass the stale-value guard

## 0.9.20.22
- Local storage key is built from the field set instead of instanceId

## 0.9.20.21
- Read mode on Service remembers table state, color rules and views in the viewer's browser

## 0.9.20.19
- Totals from visual calculations in the Values field (promoteTotals)

## 0.9.20.18
- Read-only mode on Service: column drag and color rules work but are not persisted
- High contrast mode shows a border for conditional colors

## 0.9.20.17
- Totals are matched by name first
- Export continues after loading finishes or the cap is reached
- Sort retries every 3 s up to 9 times, then the status bar warns that the model has not sorted
- Added Load all in the column menu; color names follow the Power BI language

## 0.9.20.16
- Waits for the host to confirm the sort and compares the order the host actually applied
- Sort commands are resent when the host drops them while the page is opening

## 0.9.20.15
- Added the Totals field (whole-data totals from measures)
- Grouping and CSV export load all data (up to the cap) first

## 0.9.20.14
- Load more rows when scrolling to the end
- A new data set starts at the first chunk; resent start of the same set does not request more

## 0.9.20.12
- Added a click-based color rule helper; menu counts show + and the row basis when data is incomplete
- Click-based helpers to build and edit color rules text

## 0.9.20.10
- Diagnostic log records whether the host sends whole-data totals

## 0.9.20.9
- Waits for the host echo of a sent filter before accepting its state

## 0.9.20.8
- Blank-value label follows the Power BI language
- Blank label comes from the localization strings so searching "Blank" in the menu works
- Filter menu pins the empty value at the top so it is always tickable

## 0.9.20.7
- Constant per-column colors are read from the current update

## 0.9.20.5
- Color rules are evaluated by the visual; constant-color slots per measure added to the Format pane
- Load cap check counts the held set, not the raw chunk; column kind falls back to the type announced by Power BI
- Stale host state right after a send is not treated as a user change
- Column kind declared by Power BI is used when no non-empty value is available to infer the type
- Color rules (Format > Conditional formatting > Color rules) are evaluated by the visual itself

## 0.9.20.4
- Added a user-configurable load cap (toolbar loadCap); diagnostic log for fx colors in table mapping

## 0.9.20.2
- The model's order is used when it already matches the sort arrow

## 0.9.20.1
- Table sort follows the sort order held by the host
- Sort order held by the host is read from metadata.columns

## 0.9.20.0
- Switched to table mapping so the model can sort all data with applyCustomSort

## 0.9.19.2
- Added filter-before-display mode (blocking filter sent immediately)

## 0.9.19.1
- Whole-table search with incomplete data lets the model search the single matching text column

## 0.9.19.0
- Chain data is kept so columns can be redrawn after a drag without refetching
- Added drag-to-reorder columns, remembered in the table state
- Column order set by dragging is saved; applyOrder and moveKey added

## 0.9.18.8
- Page filters built from incomplete loaded rows are reported to the user

## 0.9.18.7
- A full date typed in a date column's search box matches that whole day and can be pushed to the model

## 0.9.18.6
- A late-returned older saved value no longer overwrites a view that was just saved
- Hidden columns with active filters are reported on the filter chip

## 0.9.18.5
- Pasted list values match the real value regardless of case
- Column menu keeps slicer-style include/exclude mode when data is incomplete
- Tick filter gained an exclude mode (NOT_KEY) for incomplete data

## 0.9.18.4
- Added the cfIcon switch (conditional color as a dot)

## 0.9.18.3
- Added multiple saved views
- Added the saved views panel
- Named saved views stored inside the visual

## 0.9.18.2
- Added hide column
- Hidden columns are saved with the view

## 0.9.18.1
- Added column resize handle with double-click to restore the auto width
- Column widths set by dragging are saved with the view

## 0.9.18.0
- Data bars recompute their range when toggled or recolored
- Data bars (barRange, barOf)

## 0.9.17.10
- CSV export notes when only the loaded rows are included
- Total row label says when it covers only the loaded rows

## 0.9.17.9
- Status shows a waiting state while the model filter has not been returned

## 0.9.17.8
- Detects when the host drops the visual's selfFilter and sends it again

## 0.9.17.7
- Pasted values not found in the loaded rows are sent to the model filter

## 0.9.17.5
- Tick-list filters can be sent to the model filter

## 0.9.17.4
- Removed the segment-by-segment loading mode (::seg); reduced diagnostics to a single command

## 0.9.17.2
- Bookmark-restored page filters are sent to the model filter from the first chunk

## 0.9.16.0
- Search boxes under column headers; closing them clears their text
- Per-column search boxes (cs)
- Column kind detection is cached per values array to keep sorting fast at a million rows

## 0.9.14.2
- A late-returned old saved state is ignored instead of being restored

## 0.9.14.1
- Added the ::diag diagnostic event log

## 0.9.14.0
- Clearing a row selection keeps the page-wide filter that comes from column filters and search

## 0.9.13.0
- Row clicks, filters and search are sent to the whole page with applyJsonFilter (BasicFilter and TupleFilter) instead of selectionManager.select

## 0.9.12.0
- Removed supportsHighlight from capabilities so the visual is always filtered by other visuals
- Distinct-value index and ranks are prepared during browser idle time after loading
- Startup self-check compares the ASCII fast comparator with the Thai collator and disables it on any mismatch
- Distinct index and sort are built in yielding chunks so idle work after load does not block the UI

## 0.9.11.0
- Frozen columns are limited to about half the visual width
- Scrolling by a few rows slides the render window instead of rebuilding it
- Distinct values are prepared per data set for the column menu
- Invalid dates are treated as empty instead of rendering NaN/NaN/NaN
- Per-column distinct data (index, ranks, menu values) is shared by sorting and the filter menu and built lazily
- Column filters and grouping use the per-column distinct index instead of per-row keys
- Page-wide filter push sends full-row ids of all passing rows up to a cap; sending fewer ids is not attempted

## 0.9.10.0
- Added data generation counter, row index and folded-text index; added debounced search for large tables
- Updates with unchanged data no longer rebuild the table, close menus or reset scroll; sort, filters and grouping survive added or removed columns
- sameValues added so an update carrying unchanged data can skip a full redraw
- Shared Thai collator replaces per-call localeCompare for faster sorting
- SearchIndex: a per-column folded-text index replaces the per-row scan for whole-table search
- toCsvCapped stops early when the size cap is exceeded
- Page-wide push limits per id mode (single-column vs multi-column)

## 0.9.9.0
- Column widths are re-measured on every new data set
