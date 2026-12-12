"use strict";
// Format pane of Master Table. Slices come from kit/i18n/slices.
// Object and property names must not change after release and must match capabilities.json; card text lives in stringResources (en-US, th-TH)
import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import { K, col, dd, num, tog, txt } from "./kit/i18n/slices";
import { PRESET_KEYS, PRESET_PROPS, PresetLook, presetKeyOf, userSet } from "./presets";
import Card = formattingSettings.SimpleCard;
import Slice = formattingSettings.Slice;
import Model = formattingSettings.Model;
import powerbi from "powerbi-visuals-api";

/** Defaults = the look the visual had before the pane existed (see visual.less) */
export const LOAD_CAP = 300000;
export const DEF = { fontSize: 12, rowHeight: 26, headerBg: "#FFFFFF", headerFg: "#5F5B57", bodyFg: "#252423", zebraColor: "#FAF9F8", gridColor: "#F3F2F1", barPos: "#118DFF", barNeg: "#D64550" };

/** Style presets: one pick fills the grid, header and row colors the author has not set (see presets.ts). */
class StyleCard extends Card {
    preset = dd("style", "preset", "Style", [["default", "Default"], ["minimal", "Minimal"], ["alternating", "Alternating rows"]]);
    name = "style"; displayName = "Style presets"; displayNameKey = K("style");
    slices: Slice[] = [this.preset];
}
class GridCard extends Card {
    fontSize = num("grid", "fontSize", "Text size", DEF.fontSize);
    fontFamily = dd("grid", "fontFamily", "Font", [["segoe", "Segoe UI"], ["sarabun", "Sarabun"]]);
    rowHeight = num("grid", "rowHeight", "Row height (px)", DEF.rowHeight);
    gridLines = tog("grid", "gridLines", "Horizontal grid lines", true);
    gridColor = col("grid", "gridColor", "Grid line color", DEF.gridColor);
    name = "grid"; displayName = "Grid"; displayNameKey = K("grid");
    slices: Slice[] = [this.fontSize, this.fontFamily, this.rowHeight, this.gridLines, this.gridColor];
}
class HeaderCard extends Card {
    background = col("header", "background", "Background", DEF.headerBg);
    fontColor = col("header", "fontColor", "Text color", DEF.headerFg);
    bold = tog("header", "bold", "Bold", true);
    name = "header"; displayName = "Column headers"; displayNameKey = K("header");
    slices: Slice[] = [this.background, this.fontColor, this.bold];
    /** One "Light text" switch per column (selector metadata), rebuilt on every update: light headers (weight 500, paler) mark columns that were added, bold ones come from the source data. */
    setColumns(cs: Array<{ key: string; name: string; light: boolean }>, label: string) {
        this.slices = [this.background, this.fontColor, this.bold, ...cs.map(c => new formattingSettings.ToggleSwitch({
            name: "light", displayName: `${c.name}: ${label}`, value: c.light, selector: { metadata: c.key } as unknown as powerbi.data.Selector,
        }))];
    }
}
class RowsCard extends Card {
    fontColor = col("rows", "fontColor", "Text color", DEF.bodyFg);
    zebra = tog("rows", "zebra", "Alternate row color", false);
    zebraColor = col("rows", "zebraColor", "Alternate color", DEF.zebraColor);
    // Colors from the fx button (conditional formatting) are shown as a dot before the number instead of filling the whole cell (a status icon without writing a measure)
    cfIcon = tog("rows", "cfIcon", "Show conditional colors as dots", false);
    name = "rows"; displayName = "Values"; displayNameKey = K("rows");
    slices: Slice[] = [this.fontColor, this.zebra, this.zebraColor, this.cfIcon];
}
/** In-cell data bars for numeric cells (no measure needed), off by default. A light bar behind the number, sized by the values in the visible rows, with the axis at zero */
class BarsCard extends Card {
    show = tog("bars", "show", "Show data bars", false);
    posColor = col("bars", "posColor", "Positive color", DEF.barPos);
    negColor = col("bars", "negColor", "Negative color", DEF.barNeg);
    name = "bars"; displayName = "Data bars"; displayNameKey = K("bars");
    slices: Slice[] = [this.show, this.posColor, this.negColor];
}
class ToolbarCard extends Card {
    show = tog("toolbar", "show", "Show toolbar", true);
    // Off by default: in some locked-down environments the button cannot be used in Desktop or Service; exporting from the Power BI more-options (...) menu returns the matching rows
    exportButton = tog("toolbar", "exportButton", "Export CSV button", false);
    colSearch = tog("toolbar", "colSearch", "Search box under each column", true);
    // For very large data (DirectQuery, hundreds of millions of rows): with no filter yet, no data is requested; the user types a filter under a column header first
    requireFilter = tog("toolbar", "requireFilter", "Show data only after a column filter", false);
    // Row cap for the rows the visual requests by itself. Memory grows with rows: measured in Desktop with table mapping, 749,976 rows used about 5.3 GB in webview2 and about 300,000 rows about 3.8 GB. Default 300,000 equals the effective cap of the earlier categorical mapping; 0 = request until Power BI's own limit
    loadCap = num("toolbar", "loadCap", "Max rows to load (0 = all)", LOAD_CAP);
    // Load more when scrolling to the end (avoids slow first load and high memory): request only the first segment, then the next ones when the user scrolls near the end or presses Load more
    lazy = tog("toolbar", "lazy", "Load more rows when scrolling near the end", true);
    beyond = tog("toolbar", "beyond", "Load past the Power BI 100 MB limit (the table keeps the rows, up to about 1 million, uses more memory)", false);
    // Recovery switch: clears every column filter, search and color filter, then turns itself off. Needed when a DirectQuery source refuses the filtered query (more than 1,000,000 rows) and the visual is replaced by an error, because these filters are not in the Filters pane.
    clearFilters = tog("toolbar", "clearFilters", "Clear all column filters", false);
    name = "toolbar"; displayName = "Toolbar"; displayNameKey = K("toolbar");
    slices: Slice[] = [this.show, this.exportButton, this.colSearch, this.requireFilter, this.loadCap, this.lazy, this.beyond, this.clearFilters];
}
class TotalsCard extends Card {
    show = tog("totals", "show", "Show total row", true);
    name = "totals"; displayName = "Totals"; displayNameKey = K("totals");
    slices: Slice[] = [this.show];
    /** One "Roll up" choice per value column (selector metadata): how group headers and the total row combine it. Auto = sum only when Power BI says the column is summed; a DAX measure shows – until the author picks Sum, Min or Max. */
    setMeasures(ms: Array<{ key: string; name: string; roll: string }>, label: string) {
        this.slices = [this.show, ...ms.map(m => { const d = dd("totals", "roll", `${m.name}: ${label}`, [["auto", "Auto"], ["sum", "Sum"], ["min", "Min"], ["max", "Max"], ["none", "None"]]);
            d.displayNameKey = undefined; d.value = d.items.find(x => x.value === m.roll) || d.items[0];
            (d as unknown as { selector: unknown }).selector = { metadata: m.key }; return d; })];
    }
}
/** Conditional formatting:
 *  1. A "Color rules" slice (a single text field, not bound to a column; the visual evaluates the rules itself, see parseColorRules in logic.ts)
 *  2. A fixed color per measure column (selector metadata), rebuilt on every update from the measures in the field wells
 *  The fx button (instanceKind ConstantOrRule) is not offered: in table mapping the host does not send per-row rule results, so a button that can be set but never colors anything would mislead users */
export class CfCard extends Card {
    name = "cf"; displayName = "Conditional formatting"; displayNameKey = K("cf");
    rules = txt("cf", "rules", "Color rules", "", "Amount: <0 red; Rows: >=1 <2 #1AAB40");
    slices: Slice[] = [this.rules];
    setMeasures(ms: Array<{ key: string; name: string }>) {
        const mk = (p: string, label: string, m: { key: string; name: string }) => new formattingSettings.ColorPicker({
            name: p, displayName: `${m.name}: ${label}`, value: { value: "" }, selector: { metadata: m.key } as unknown as powerbi.data.Selector,
        });
        this.slices = [this.rules, ...ms.flatMap(m => [mk("backColor", "Background", m), mk("fontColor", "Font color", m)])];
    }
}
export class MtSettings extends Model {
    style = new StyleCard(); grid = new GridCard(); header = new HeaderCard(); rows = new RowsCard(); totals = new TotalsCard(); bars = new BarsCard(); toolbar = new ToolbarCard(); cf = new CfCard();
    cards = [this.style, this.grid, this.header, this.rows, this.bars, this.totals, this.toolbar, this.cf];
}

/** Values actually used for drawing: numbers are clamped (users can type out-of-range values in the pane), colors that are not hex fall back to the default */
export interface Look { fontSize: number; rowHeight: number; gridLines: boolean; gridColor: string; headerBg: string; headerFg: string; bold: boolean; bodyFg: string; zebra: boolean; zebraColor: string; toolbar: boolean; exportButton: boolean; totals: boolean; colSearch: boolean; bars: boolean; barPos: string; barNeg: string; cfIcon: boolean; requireFilter: boolean; loadCap: number; cfRules: string; lazy: boolean; beyond: boolean; clearFilters: boolean; }
const clamp = (x: unknown, lo: number, hi: number, d: number) => (typeof x === "number" && isFinite(x) ? Math.min(hi, Math.max(lo, Math.round(x))) : d);
const hex = (c: { value?: { value?: string } } | undefined, d: string) => { const v = c && c.value && c.value.value; return typeof v === "string" && /^#[0-9a-f]{3}([0-9a-f]{3})?$/i.test(v) ? v : d; };
export function lookOf(s: MtSettings): Look {
    const fs = clamp(s.grid.fontSize.value, 8, 24, DEF.fontSize);
    return {
        fontSize: fs, rowHeight: Math.max(clamp(s.grid.rowHeight.value, 16, 80, DEF.rowHeight), fs + 8),
        gridLines: s.grid.gridLines.value !== false, gridColor: hex(s.grid.gridColor, DEF.gridColor),
        headerBg: hex(s.header.background, DEF.headerBg), headerFg: hex(s.header.fontColor, DEF.headerFg), bold: s.header.bold.value !== false,
        bodyFg: hex(s.rows.fontColor, DEF.bodyFg), zebra: s.rows.zebra.value === true, zebraColor: hex(s.rows.zebraColor, DEF.zebraColor),
        toolbar: s.toolbar.show.value !== false, exportButton: s.toolbar.exportButton.value === true, totals: s.totals.show.value !== false, colSearch: s.toolbar.colSearch.value !== false, requireFilter: s.toolbar.requireFilter.value === true,
        bars: s.bars.show.value === true, barPos: hex(s.bars.posColor, DEF.barPos), barNeg: hex(s.bars.negColor, DEF.barNeg), cfIcon: s.rows.cfIcon.value === true,
        cfRules: typeof s.cf.rules.value === "string" ? s.cf.rules.value : "", lazy: s.toolbar.lazy.value !== false, beyond: s.toolbar.beyond.value === true, clearFilters: s.toolbar.clearFilters.value === true,
        loadCap: s.toolbar.loadCap.value === 0 ? 0 : clamp(s.toolbar.loadCap.value, 30000, 100000000, LOAD_CAP),
    };
}

type Objs = Record<string, Record<string, unknown> | undefined> | undefined;
/** Make the Format pane show what is drawn: the preset pick, and the preset's values in slices the author has not set. */
export function showLook(s: MtSettings, look: PresetLook, objs: Objs): void {
    const key = presetKeyOf(objs), it = s.style.preset.items.find(x => x.value === key); if (it) s.style.preset.value = it;
    const cards: Record<string, Record<string, { value: unknown }>> = { grid: s.grid as never, header: s.header as never, rows: s.rows as never };
    for (const [k, o, p] of PRESET_PROPS) {
        if (userSet(objs, o, p)) continue;
        const sl = cards[o][p]; if (!sl) continue;
        const v = look[k]; sl.value = typeof v === "string" ? { value: v } : v;
    }
}
