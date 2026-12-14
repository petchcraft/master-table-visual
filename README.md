# Master Table

A Power BI custom visual for reading and filtering large tables the way people work in Excel.

Master Table shows the fields you place in it as a table. Each column has a filter menu, a condition box and a search box. Filters can stay inside the table or go to the whole page. It works with Import and DirectQuery models and makes no network requests.

Support: https://petchcraft.github.io/master-table/support.html
Privacy: https://petchcraft.github.io/master-table/privacy.html

## Features

- **Column filter menu like Excel.** Tick values, search the list, or type several values separated by commas. Invert the selection, clear one column, sort, or filter by color.
- **Condition box under each header.** Type `>1000`, `=East`, `<=31/12/2022`, a range or a pattern. Values typed for the whole page are sent to the model, so the visual is not limited to the rows it has loaded.
- **Multi-column sort.** The sort level is shown on the header when the column is wide enough.
- **Group, freeze, hide and reorder columns.** Column widths can be dragged.
- **Totals.** Choose the aggregation per column, or give whole-data total measures so the total row does not depend on how many rows are loaded.
- **Formatting.** Data bars, color rules (with sort and filter by color), a single text size that scales every part, header weight per column, and a Thai or Latin font.
- **Wide tables.** Tables with more than 60 columns draw only the columns on screen, so scrolling and sorting stay fast as the column count grows (measured in browser tests up to 2,000 columns).
- **Reading mode.** A viewer's own layout can be kept in their browser through the Power BI local storage service. "Reset table" returns to the report's layout.
- **Export.** CSV export through the Power BI download service (off by default).
- **Accessibility.** Keyboard navigation and high contrast mode.
- **Languages.** English and Thai.

## Data roles

| Role | What to put there |
|---|---|
| Rows | Columns to show and filter (text, numbers, dates) |
| Values | Measures or numeric columns |
| Totals (whole data) | Optional measures that give whole-data totals, for example `CALCULATE([Amount], ALLSELECTED(Table))`. Each one is matched to the value column with the same name once words such as Total, All or Sum of are removed ("Total Amount" goes with "Sum of Amount"); with no name match at all they follow the order of Values. The total row uses them instead of adding up the loaded rows. A measure placed in both Values and Totals stays a value column |

## Known limitations

- **Export to PDF or PowerPoint, and email subscriptions.** Power BI draws custom visuals in these outputs only when they are certified. Until Master Table is certified it appears there as an empty or error box.
- **Totals from visual calculations.** A visual calculation in Values whose name has a total word (Total, All, รวม) is used as the total row only when every loaded row has the same value. With a single row loaded, an ordinary measure named like that can be taken as a total until more rows load.
- **The same measure in Values and in Totals.** Power BI sends it once, so it is shown as a value column and its Total cell shows – . Put a separate total measure in Totals, for example `CALCULATE([Amount], ALLSELECTED('Table'))`.
- **Month and weekday names in Power BI Desktop.** Custom date formats such as "dd mmm yyyy" use the Power BI display language for names. Desktop's native table uses the Windows regional format instead, so with an English Desktop on Thai Windows the native table shows 03 ม.ค. 2024 and the visual shows 03 Jan 2024. In the Power BI service both follow the same language. Named formats (Short Date, Long Date) show dd/mm/yyyy.
- **While a slow DirectQuery query runs.** Power BI Desktop sends the visual no field list until the first rows arrive, so the table can show its start page ("Drag columns into Rows") for that time even though fields are bound. When the field list does arrive first, the table says it is waiting for data from the model.

## Build

Requirements: Node.js 18 or later.

```
npm ci
npx pbiviz package
```

The package is written to `dist/`. To check the certification rules:

```
npx pbiviz package --certification-audit
npx eslint src
npm audit
```

## Privacy

The visual does not collect, store or send data outside Power BI. It does not call web services, send telemetry or load files from the internet. See the privacy page above for details.

## License

MIT, see [LICENSE](LICENSE). The embedded Sarabun font is under the SIL Open Font License 1.1, see [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
