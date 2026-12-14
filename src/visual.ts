// Master Table: a table visual built for large datasets.
// Filtering: clicking a row sends a selection (Ctrl+click for several rows, click an empty area to clear). Column-header filters can filter the whole page (applyJsonFilter).
// The visual is always filtered by slicers and other visuals, like a native table. supportsHighlight is deliberately absent from capabilities: with it, visuals that have no measure are not cross-filtered. The highlight-reading code is kept but has no effect while the flag is off.
// Features: frozen left columns, Excel-style filter menu (search in list, select all, invert, paste a list, sort), whole-table search, multi-column sort (Shift+click on a header), virtual scrolling.
// All cell text is set with textContent (never parsed as HTML). Pure logic lives in logic.ts, which has unit tests.
import powerbi from "powerbi-visuals-api";
import "./../style/visual.less";
import { setDateLocale, cellFormat, totalFormat, Acc, withFiltersOf, totalColor, colorSources, looksLikeColors, fieldColor, capReached, cmp, key as vkey, readableOn, ensureContrast, themeFill, GroupFold, Col, View, Distinct, Item, ColDesc, colKindOf, fmt, asDate, saveView, loadView, toCsvCapped, aggOf, visibleRows, groupItems, parseList, matchList, rollUp, foldText, widthSamples, SearchIndex, sameColDescs, barRange, barOf, COL_W_MIN, COL_W_MAX, SavedViewItem, parseViews, addView, viewsFull, VIEWS_MAX, dropView, NOT_KEY, remapCase, applyOrder, moveKey, orderOfState, hostSortsOf, parseColorRules, colorTally, colorAsCond, ColorRule, ColorPick, ruleColors, LBL, menuTop , ruleText, addRule, removeRule, rulesOfCol, SWATCHES } from "./logic";
import { runRenderingUntilComplete, reasonOf } from "./kit/host/rendering";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import { initLocalization, T } from "./kit/i18n/i18n";
import { hcPalette } from "./kit/color/hc";
import { MtSettings, Look, lookOf, showLook } from "./settings";
import { applyPreset, lineMix, presetOwns } from "./presets";
import { ChainGuard } from "./chain";
import { SegAcc } from "./segacc";
import { categoricalOfTable, splitTotals, totalsFor, promoteTotals } from "./tableview";
import { planPageFilter, planSelection, canonOf, decodeFilters, rowsOfTuples, viewFiltersOf, TUPLE_MAX_ROWS, SLOW_VALUES, colSearchOf, selfFiltersOf, searchRouteOf, blockFilterOf } from "./jsonfilter";
import IVisual = powerbi.extensibility.visual.IVisual;
import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import ISelectionId = powerbi.visuals.ISelectionId;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
/** Visual version, written in the first diagnostic line (kept equal to pbiviz.json by tests/version.test.mjs). */
const MT_VER = "0.9.20.100";

const MAX_BODY_PX = 15000000, RENDER_WATCHDOG_MS = 15000, PREBUILD_MIN_ROWS = 20000, PREBUILD_MAX_BYTES = 200 * 1024 * 1024, BUF = 12, SEARCH_MS = 200, SEARCH_DEBOUNCE_MIN = 3000, CSV_MAX_CHARS = 30 * 1048576;
const el = <K extends keyof HTMLElementTagNameMap>(t: K, cls = "", txt?: string): HTMLElementTagNameMap[K] => {
    const e = document.createElement(t); if (cls) e.className = cls; if (txt !== undefined) e.textContent = txt; return e;
};
const n0 = (x: number) => x.toLocaleString("en-US");

/** Data bar color: the user's hex color at about 28% opacity, so numbers on the bar stay readable. */
/** Tables wider than this draw only the columns on screen (measured: 300 columns took 70 ms per scroll step and 2,000 columns 3.9 s per sort when every cell was drawn). */
const VCOL_MIN = 60, VCOL_BUF = 6;
function barColor(h: string): string {
    const x = h.replace("#", ""), f = x.length === 3 ? x.split("").map(c => c + c).join("") : x;
    return `rgba(${parseInt(f.slice(0, 2), 16)}, ${parseInt(f.slice(2, 4), 16)}, ${parseInt(f.slice(4, 6), 16)}, 0.28)`;
}

/** Data returned by the chain; kept so columns can be redrawn after a drag-reorder without asking the host for data again. */
type Eff = { cats: powerbi.DataViewCategoryColumn[]; vals: powerbi.DataViewValueColumn[]; n: number; complete: boolean; how: string };
/** Thin funnel drawn with SVG elements (no innerHTML); the stroke keeps the same width at every text size so the line stays crisp. */
function funnelIcon(): SVGSVGElement {
    const ns = "http://www.w3.org/2000/svg", svg = document.createElementNS(ns, "svg"), p = document.createElementNS(ns, "path");
    svg.setAttribute("viewBox", "0 0 12 12"); svg.setAttribute("aria-hidden", "true"); svg.setAttribute("focusable", "false");
    p.setAttribute("d", "M1.5 2.5h9L7 6.6V9.8L5 8.8V6.6Z"); p.setAttribute("fill", "none"); p.setAttribute("stroke", "currentColor");
    p.setAttribute("stroke-width", "1.15"); p.setAttribute("stroke-linejoin", "round"); p.setAttribute("vector-effect", "non-scaling-stroke");
    svg.appendChild(p); svg.classList.add("fun"); return svg;
}
/** Menu chevron drawn like the funnel (same stroke, about 8 px wide at text size 12): the ▾ character was only 4 px wide and hard to see or tap on a phone. */
function chevIcon(): SVGSVGElement {
    const ns = "http://www.w3.org/2000/svg", svg = document.createElementNS(ns, "svg"), p = document.createElementNS(ns, "path");
    svg.setAttribute("viewBox", "0 0 12 12"); svg.setAttribute("aria-hidden", "true"); svg.setAttribute("focusable", "false");
    p.setAttribute("d", "M2.4 4.4 6 8l3.6-3.6"); p.setAttribute("fill", "none"); p.setAttribute("stroke", "currentColor");
    p.setAttribute("stroke-width", "1.15"); p.setAttribute("stroke-linecap", "round"); p.setAttribute("stroke-linejoin", "round"); p.setAttribute("vector-effect", "non-scaling-stroke");
    svg.appendChild(p); svg.classList.add("chev"); return svg;
}
/** Sort arrow with a stem (thin line, same family as the chevron and the funnel), so it never reads as the menu chevron. */
function arrowIcon(up: boolean): SVGSVGElement {
    const ns = "http://www.w3.org/2000/svg", svg = document.createElementNS(ns, "svg"), p = document.createElementNS(ns, "path");
    svg.setAttribute("viewBox", "0 0 12 12"); svg.setAttribute("aria-hidden", "true"); svg.setAttribute("focusable", "false");
    p.setAttribute("d", up ? "M6 10.2V2M2.9 5.1 6 2l3.1 3.1" : "M6 1.8V10M2.9 6.9 6 10l3.1-3.1"); p.setAttribute("fill", "none"); p.setAttribute("stroke", "currentColor");
    p.setAttribute("stroke-width", "1.15"); p.setAttribute("stroke-linecap", "round"); p.setAttribute("stroke-linejoin", "round"); p.setAttribute("vector-effect", "non-scaling-stroke");
    svg.appendChild(p); svg.classList.add("arr"); return svg;
}

export class Visual implements IVisual {
    private host: IVisualHost; private sel: ISelectionManager; private root: HTMLElement;
    private cols: Col[] = []; private idCache: Array<ISelectionId | undefined> = []; private n = 0; private nCat = 0;
    private hl: (number | null)[][] | null = null; private hlRow: boolean[] | null = null;
    private view: View = { filters: new Map(), search: "", sorts: [], cs: new Map() }; private csOn = true; private csTimer = 0;
    private rows: number[] = []; private freeze = 1; private widths: number[] = []; private sendToPage = true;
    private colKeys: string[] = [];
    private groups: number[] = []; private collapsed = new GroupFold(); private items: Item[] = []; private gbar!: HTMLElement;
    private bar!: HTMLElement; private status!: HTMLElement; private chips!: HTMLElement; private wrap!: HTMLElement;
    private table!: HTMLTableElement; private tbody!: HTMLTableSectionElement; private tfoot?: HTMLTableSectionElement; private showTotal = true; private bars: { pos: string; neg: string } | null = null; private cfIcon = false; private barRng: Array<{ lo: number; hi: number } | null> = []; private menu: HTMLElement | null = null;
    private selRows = new Set<number>(); private jfCanon = "none"; private jfNB = "none"; private jfDec: ReturnType<typeof decodeFilters> = null; private sent = new Map<string, number>(); private sentEver = new Set<string>(); private sendT = 0; private awaitC = ""; private awaitPrev = "";
    // gen = data generation (bumped only when the data really changes); own = the set we sent to the host ourselves; rindex = row index used to match ids held by the host; sidx = folded-text search index; snap = previous data, kept for comparison.
    private gen = 0; private sidx: SearchIndex | null = null; private snap: ColDesc[] | null = null;
    private fz = 0; private wd = 0; private ptrDown = false; private lite = false; private pbCancel: (() => void) | null = null; private lastFetch = ""; private pagePushed = false; private scrollWant: [number, number] | null = null; private rTimer = 0;
    private lastJson = ""; private saveTimer = 0; private known = new Set<string>(); private stAck = false; private reSelf = false;
    // Request the next chunk only once per received chunk (per the fetchMoreData documentation). ChainGuard (chain.ts) prevents mixing data from different data sets.
    private fmCalls = 0; private lastDv: unknown = null; private lastN = -1; private chain = new ChainGuard<powerbi.DataViewCategoryColumn, powerbi.DataViewValueColumn>();
    // The segment-by-segment mode (::seg) was removed: memory grows to about 1.8 KB per row. Large data relies on selfFilter so the model does the filtering (segacc.ts is kept as a toolkit file).
    private selfT0 = 0; private selfOn = false; private sfHost = false; private selfCanon = ""; private selfTimer = 0; private sfSeen = false;
    // Diagnostic event log for Desktop: always keeps the last 150 lines and shows them when ::diag is typed in the search box (type it again to hide). No data leaves the visual.
    private dl: string[] = []; private dt0 = Date.now(); private dpane: HTMLElement | null = null; private dseq = 0; private q!: HTMLInputElement;
    private pushed = false; private pageNote!: HTMLElement; private qTimer = 0;
    private fss!: FormattingSettingsService; private settings = new MtSettings(); private rh = 26; private fs = 12; private wFs = 0; private ff = "segoe"; private bgHex = "#FFFFFF"; private rollOver = new Map<string, string>(); private hdCv: CanvasRenderingContext2D | null = null; private cg: HTMLElement | null = null; private hintCv: CanvasRenderingContext2D | null = null; private hintFont = ""; private rootFf = "\"Segoe UI\", Tahoma, sans-serif"; private rollJ = ""; private fgHex = "#252423"; private lightCols = new Set<string>(); private lightJ = ""; private wCols: Col[] | null = null; private userW = new Map<string, number>(); private hidden = new Set<string>(); private order: string[] = []; private tableMode = false; private hostSort = false; private hostKey = ""; private requireF = false; private capN = 0; private capSet = false; private routeQ = ""; private routeK = ""; private lastEff: Eff | null = null; private lastO: VisualUpdateOptions | null = null; private replay = false; private dragKey = "";
    private views: SavedViewItem[] = []; private viewsJson = ""; private viewsSent: string[] = []; private exBtn!: HTMLButtonElement;
    private cats: powerbi.DataViewCategoryColumn[] = [];
    private win = [-1, -1]; private cw = { on: false, c0: 0, c1: 0 }; private loadSt: "complete" | "loading" | "limit" | "partial" = "complete";
    private vcTot = new Set<string>();   // Names of totals that come from a visual calculation (promoteTotals).
    private modelTot: (powerbi.PrimitiveValue | null)[] = []; private modelTotSrc: (string | null)[] = []; private modelTotKey: string[] = [];   // Whole-data totals from measures in the Totals field, in the host's value-column order; modelTotKey = query key of each, so a reordered column still finds its own total.
    private sortWant: string | null = null; private sortTry = 0; private sortFail = false; private sortFailWant = ""; private srtNow = ""; private sortTimer = 0;   // Waiting for the host to confirm the sort (Service drops sort commands issued while the page is opening).
    private lazyN = 0; private chunkN = 0; private lazySet = false; private pendExport = false;
    private acc = new SegAcc<powerbi.DataViewCategoryColumn, powerbi.DataViewValueColumn>(); private beyondOn = false;
    private ro = false; private roSaid = false; private lazyAt = 0;
    // Read mode on Service: table state, color rules and views are remembered in the viewer's browser (local storage API v2). rep* holds the report's own values (not written by us); a non-null ls* overrides the report's.
    private ls: powerbi.extensibility.IVisualLocalStorageV2Service | null = null; private lsRec: { b?: string; s?: string; rb?: string; r?: string; vb?: string; v?: string } | null = null; private lsDone = false; private lsActive = false; private lsK = ""; private lsAsked = false;   // Typed to match the real API: remove() returns void, so chaining .catch on it throws on Service.
    private lsForce = ""; private lsRules: string | null = null; private lsViews: string | null = null; private repState = ""; private repRules = ""; private repViews = ""; private firstJ = ""; private mineState = new Set<string>(); private rulesSent = new Set<string>(); private lsBtn!: HTMLButtonElement;   // Opened read-only on Service (viewMode is View, not Desktop): persistProperties is not stored permanently. Load more on scroll: lazyN = number of rows that is enough (0 = first chunk of a new data set), lazySet = stop and wait for the user to scroll.
    private cfRules = ""; private cfBad: string[] = []; private cfR: Array<{ bg: string[]; fg: string[]; gbg?: boolean; gfg?: boolean } | undefined> = []; private cfRuleList: ColorRule[] = [];   // Color rules evaluated by the visual itself (by overall column index).
    private kr = -1; private cf: Array<{ bg: string[]; fg: string[] }> = []; private cfConst = new Map<string, { cb: string; cfc: string }>(); private cfConstJ = "[]";   // Row that currently has keyboard focus (position in items, not the data row number).

    constructor(o: VisualConstructorOptions) {
        this.host = o.host; this.fss = new FormattingSettingsService((initLocalization(this.host as never) || undefined) as never); this.sel = this.host.createSelectionManager(); this.root = o.element; this.root.classList.add("mt");
        LBL.blank = T("Msg_blankLabel", "(Blank)"); LBL.yes = T("Msg_true", "True"); LBL.no = T("Msg_false", "False");   // Blank and boolean labels follow the Power BI language.
        setDateLocale((this.host as unknown as { locale?: string }).locale);
        // The selection sent by the host (bookmark, click on another visual) is the source of truth for drawing, not our own variable.
        this.root.addEventListener("contextmenu", (e) => { e.preventDefault(); this.sel.showContextMenu({} as ISelectionId, { x: e.clientX, y: e.clientY }); });
        this.root.addEventListener("keydown", (e) => { if (e.key === "Escape" && !(e.target as HTMLElement).closest("input,textarea")) this.clearSel(); });
        this.root.addEventListener("click", (e) => {
            const t = e.target as HTMLElement;
            if (this.menu && !this.menu.contains(t) && !t.closest(".hb")) this.closeMenu();
            if (t.closest("tr.r") || t.closest(".bar") || t.closest(".menu") || t.closest("th")) return;
            this.clearSel();
        });
        this.bar = el("div", "bar"); this.root.appendChild(this.bar);
        const q = el("input", "q"); this.q = q; q.type = "search"; q.placeholder = T("Msg_search", "Search table"); q.setAttribute("aria-label", q.placeholder);
        // Search debounce: on large tables (more than SEARCH_DEBOUNCE_MIN rows) consecutive keystrokes are computed once, 200 ms after typing stops. Small tables compute immediately (cheaper than one frame, no reason to delay).
        // pushPage waits 400 ms, always longer, so it uses the rows already computed.
        q.addEventListener("input", () => {
            // Only one command remains. Input starting with :: is a command being typed and is not used as a search term.
            // A lone ":" is the first keystroke of "::", so it is not searched either.
            if (q.value.trimStart().startsWith("::") || q.value.trim() === ":") { if (q.value.trim() === "::diag") { q.value = this.view.search; this.toggleDiag(); } return; }
            this.view.search = q.value; clearTimeout(this.rTimer);
            if (!this.cols.length) return;   // landing page (no Rows fields): nothing to search, and the kept filters refer to columns that are gone
            if (this.n > SEARCH_DEBOUNCE_MIN) this.rTimer = window.setTimeout(() => this.refresh(), SEARCH_MS); else this.refresh();
            clearTimeout(this.qTimer); this.qTimer = window.setTimeout(() => this.pushPage(), 400);
        });
        const tg = el("label", "tg"); const cb = el("input"); cb.type = "checkbox"; cb.checked = true;
        cb.addEventListener("change", () => { this.sendToPage = cb.checked; this.pushPage(); });
        tg.append(cb, el("span", "", T("Msg_sendPage", "Filter the whole page")));
        this.status = el("span", "st"); this.chips = el("span", "chips");
        this.gbar = el("span", "gbar"); this.pageNote = el("span", "st warn");
        const ex = el("button", "mb", T("Msg_export", "Export CSV")); ex.title = T("Msg_exportTip", "Export the rows you see now (with filters, search and sort) as a CSV file");
        ex.addEventListener("click", (e) => { e.stopPropagation(); this.exportCsv(); }); this.exBtn = ex;
        // Several saved views: Desktop bookmarks do not restore the visual's table state, so views are stored in mtViews ourselves.
        const vb = el("button", "mb", T("Msg_views", "Shortcuts ▾")); vb.title = T("Msg_viewsTip", "Shortcuts to table layouts you saved (filters, sort, grouping, hidden columns, widths): save the current one, or click a name to switch back");
        vb.addEventListener("click", (e) => { e.stopPropagation(); if (this.menu && this.menu.classList.contains("vmenu")) this.closeMenu(); else this.openViews(vb); });
        this.lsBtn = el("button", "more lsr", T("Msg_lsReset2", "Reset table")); this.lsBtn.title = T("Msg_lsResetTip", "Clear what you changed in this table (sort, hidden columns, widths, colors, shortcuts) and go back to how the report author set it"); this.lsBtn.addEventListener("click", (e) => { e.stopPropagation(); this.lsReset(); }); this.lsBtn.style.display = "none";
        this.bar.append(q, this.status, tg, vb, ex, this.pageNote, this.lsBtn, this.chips, this.gbar);
        this.lsStart();
        this.dlog(`I start v=${MT_VER} epoch=${this.dt0} nav=${Math.round(performance.timeOrigin)}`);   // Page-open time is split into visual code load and waiting for data.
        this.wrap = el("div", "wrap"); this.root.appendChild(this.wrap);
        // Until the first update the host is still running the visual's query (20 s on a 50-million-row model): say so instead of an empty area. The first update replaces it.
        this.wrap.append(el("div", "empty land", T("Msg_waitModel", "Waiting for data from the model")));
        this.wrap.addEventListener("scroll", () => { this.hideTip(); if (this.cw.on && this.colWinMoved()) this.repaintCols(); else this.paintBody(false); if (this.lazySet && performance.now() - this.lazyAt > 300 && this.wrap.scrollTop + this.wrap.clientHeight * 3 >= this.wrap.scrollHeight) this.loadMore(); });
        // Tooltip: shows the hovered row (position taken from the tr id set by paintKey); hidden when the pointer leaves the visual, on press, or on typing.
        this.wrap.addEventListener("mousemove", (e) => { const tr = (e.target as HTMLElement).closest("tr.r, tr.grp") as HTMLElement | null; if (tr && tr.id) this.showTip(Number(tr.id.slice(4)), e); else this.hideTip(); });
        this.root.addEventListener("mouseleave", () => this.hideTip());
        this.root.addEventListener("pointerdown", () => { this.ptrDown = true; this.hideTip(); this.root.classList.remove("kbd"); }, true);
        const up = () => { this.ptrDown = false; };   // the press is over (focus from it has already happened, between pointerdown and pointerup)
        this.root.addEventListener("pointerup", up, true); this.root.addEventListener("pointercancel", up, true); this.root.addEventListener("pointerleave", up);   // a mouse or touch hides the keyboard focus ring
        // While a column is being dragged, no text box takes the drop (the dragged column must not turn into search text).
        const noDrop = (e: DragEvent) => { if (this.dragKey && (e.target as HTMLElement)?.closest?.("input, textarea")) { e.preventDefault(); if (e.dataTransfer) e.dataTransfer.dropEffect = "none"; } };
        this.root.addEventListener("dragover", noDrop, true); this.root.addEventListener("drop", (e) => { noDrop(e); if (this.dragKey && (e.target as HTMLElement)?.closest?.("input, textarea")) e.stopPropagation(); }, true);
        // Keyboard (supportsKeyboardFocus): Tab enters the table; Up/Down, PageUp, PageDown, Home and End move the row; Enter or Space selects (Ctrl adds);
        // Left/Right on a group header collapse or expand it; Shift+F10 or the Menu key opens the context menu; Esc clears the selection.
        // Tabbing into the table can scroll the outer overflow:hidden box until the toolbar leaves the screen, so the scroll position is always restored.
        this.root.addEventListener("scroll", () => { if (this.root.scrollTop || this.root.scrollLeft) { this.root.scrollTop = 0; this.root.scrollLeft = 0; } });
        this.wrap.tabIndex = 0; this.wrap.setAttribute("role", "grid");
        this.wrap.setAttribute("aria-label", T("Msg_gridLabel", "Table. Arrow keys move between rows, Enter selects, Ctrl+Enter adds to selection, Esc clears"));
        this.wrap.addEventListener("keydown", (e) => { this.root.classList.add("kbd"); this.onKey(e); });   // the focus ring shows only for keyboard users
        // Focus that comes from a mouse or touch press must not redraw the rows: the row under the pointer would be replaced between mousedown and mouseup,
        // and the browser then sends no click (the first click on a row selected nothing). Only keyboard focus (Tab) puts the keyboard row on the first row.
        this.wrap.addEventListener("focus", () => { if (this.ptrDown) return; if (this.kr < 0 && this.items.length) { this.kr = 0; this.showKey(); } });
    }

    public getFormattingModel(): powerbi.visuals.FormattingModel { return this.fss.buildFormattingModel(this.settings); }

    /** Format-pane values go into CSS variables (styles read the variables); row height also drives virtual scrolling. */
    /** Colors: (1) Windows High Contrast mode uses the three system colors everywhere (the Format pane is ignored); (2) colors set in the Format pane; (3) if unset, foreground and background come from the report theme. */
    private applyLook(k: Look, objs?: powerbi.DataViewObjects) {
        const s = this.root.style, px = (n: number) => n + "px", hc = hcPalette(this.host.colorPalette);
        const set = (o: string, p: string) => !!(objs && objs[o] && (objs[o] as Record<string, unknown>)[p] !== undefined) || presetOwns(objs as never, o, p);   // set by the author, or changed by the chosen style preset: beats the theme
        const pal = this.host.colorPalette as unknown as { foreground?: { value?: string }; background?: { value?: string } };
        const tfg = !hc && typeof pal?.foreground?.value === "string" ? pal.foreground.value : "", tbg = !hc && typeof pal?.background?.value === "string" ? pal.background.value : "";
        const bg = hc ? hc.bg : tbg || "#ffffff", fg = hc ? hc.fg : set("rows", "fontColor") ? k.bodyFg : tfg || k.bodyFg;
        this.bgHex = String(bg).toUpperCase(); this.fgHex = String(fg).toUpperCase();   // used to keep conditional colors readable on the theme
        this.root.classList.toggle("hc", !!hc);
        s.setProperty("--mt-bg", bg); s.setProperty("--mt-fg", fg);
        s.setProperty("--mt-hbg", hc ? hc.bg : set("header", "background") ? k.headerBg : tbg || k.headerBg);
        s.setProperty("--mt-hfg", hc ? hc.fg : set("header", "fontColor") ? k.headerFg : "color-mix(in srgb, var(--mt-fg) 74%, var(--mt-bg))");   // house header gray (#5F5B57 on white) mixed from the theme text, readable on dark themes too
        // Total row: follows the header colors only when the author set them (old reports); otherwise it uses the body colors, so a dark preset header does not darken the totals.
        const own = (o: string, p: string) => !!(objs && objs[o] && (objs[o] as Record<string, unknown>)[p] !== undefined);
        s.setProperty("--mt-fbg", hc ? hc.bg : own("header", "background") ? k.headerBg : bg); s.setProperty("--mt-ffg", hc ? hc.fg : own("header", "fontColor") ? k.headerFg : fg);
        s.setProperty("--mt-flab", hc ? hc.fg : own("header", "background") || own("header", "fontColor") ? "var(--mt-ffg)" : "var(--mt-hfg)");   // the "Total" label is a label like the headers: header gray, while the total numbers stay black
        // Selection color blends blue with the background: light blue on light themes, dark blue on dark themes; text uses the theme color, readable on both.
        s.setProperty("--mt-selbg", hc ? hc.sel : "color-mix(in srgb, #0078d4 22%, var(--mt-bg))"); s.setProperty("--mt-selfg", hc ? hc.bg : "inherit");
        s.setProperty("--mt-fs", px(k.fontSize)); s.setProperty("--mt-rh", px(k.rowHeight)); s.setProperty("--mt-grid", hc ? hc.fg : !k.gridLines ? "transparent" : set("grid", "gridColor") ? k.gridColor : "color-mix(in srgb, var(--mt-fg) 14%, var(--mt-bg))");
        s.setProperty("--mt-line", hc ? hc.fg : `color-mix(in srgb, var(--mt-fg) ${lineMix(objs as never)}%, var(--mt-bg))`);   // structural lines follow the text and background colors, so they stay faint on any theme
        s.setProperty("--mt-hw", k.bold ? "600" : "400"); s.setProperty("--mt-zb", hc || !k.zebra ? bg : set("rows", "zebraColor") ? k.zebraColor : "color-mix(in srgb, var(--mt-fg) 5%, var(--mt-bg))");
        if (this.showTotal !== k.totals) { this.showTotal = k.totals; this.paintTotal(); }
        // Data bars: changing the on/off switch or the color recomputes the range and redraws the rows.
        const bk = k.bars ? { pos: barColor(k.barPos), neg: barColor(k.barNeg) } : null;
        if (this.cfIcon !== k.cfIcon) { this.cfIcon = k.cfIcon; if (this.table && this.cols.length) this.paintBody(true); }
        if (!this.rulesSent.has(k.cfRules)) this.repRules = k.cfRules;
        const effR = this.lsRules ?? k.cfRules;
        if (this.cfRules !== effR) { this.cfRules = effR; if (this.table && this.cols.length) this.rulesChanged(); }   // A color filter or color sort is active: rows must be recomputed against the new rules.
        if (JSON.stringify(bk) !== JSON.stringify(this.bars)) { this.bars = bk; if (this.table && this.cols.length) { this.calcBars(); this.paintBody(true); } }
        // Search boxes under the column headers: closing them also clears all their text (an invisible filter must not linger).
        if (this.requireF !== k.requireFilter) { this.requireF = k.requireFilter; if (this.cols.length) { if (this.requireF) this.reconcileSelf(); else this.pushSelf(); this.paintStatus(); } }
        if (this.csOn !== k.colSearch) { this.csOn = k.colSearch; if (!k.colSearch && this.view.cs?.size) { this.view.cs.clear(); if (this.cols.length) { this.build(); this.refresh(); this.pushPage(); } if (this.selfOn) this.pushSelf(); } else if (this.table && this.cols.length) { this.build(); this.paintBody(true); this.paintTotal(); } }
        // Format pane recovery switch: clear column filters, search and color filter, update the model and the page, then switch it back off.
        if (k.clearFilters) {
            this.dlog("R clear filters"); this.clearMtFilters();
            this.host.persistProperties({ merge: [{ objectName: "toolbar", selector: null, properties: { clearFilters: false } }] });
        }
        this.bar.style.display = k.toolbar ? "" : "none"; this.exBtn.style.display = k.exportButton ? "" : "none";
        if (this.rh !== k.rowHeight) { this.rh = k.rowHeight; this.win = [-1, -1]; }
        this.fs = k.fontSize;
        // Font: Segoe UI like Power BI, or the embedded Sarabun. Widths are measured with the drawn font, so measure again once Sarabun has loaded.
        const g = (objs && objs.grid) as Record<string, unknown> | undefined, ff = g && g.fontFamily === "sarabun" ? "sarabun" : "segoe";
        if (ff !== this.ff) {
            this.ff = ff; this.wFs = 0; this.root.style.setProperty("--mt-ff", ff === "sarabun" ? "\"MT Sarabun\", \"Segoe UI\", Tahoma, sans-serif" : "\"Segoe UI\", Tahoma, sans-serif");
            if (ff === "sarabun" && document.fonts) Promise.all([document.fonts.load("12px \"MT Sarabun\"", "\u0E01A"), document.fonts.load("600 12px \"MT Sarabun\"", "\u0E01A")]).then(() => { if (this.ff === "sarabun" && this.cols.length) { this.wFs = 0; this.relayout(); } }, () => undefined);
        }
    }

    /** Called by the host when the visual is removed. Pending timers hold the visual and the last update's rows (the rendering watchdog for 15 s),
     *  so cancel them and let the removed visual be freed at once; a change the user made in the last moment is saved now instead of being dropped. */
    public destroy() {
        clearTimeout(this.wd); clearTimeout(this.rTimer); clearTimeout(this.csTimer); clearTimeout(this.sortTimer);
        this.pbCancel?.(); this.pbCancel = null;
        if (this.saveTimer) { clearTimeout(this.saveTimer); try { this.saveNow(); } catch (e) { this.dlog(`destroy save ${String(e).slice(0, 60)}`); } }
    }

    public update(o: VisualUpdateOptions) {
        // renderingStarted fires on every update; renderingFinished fires only when all data is drawn (pending segments do not fire it), so Performance Analyzer times correctly and PDF export knows rendering is complete.
        // If a pending chunk never gets a following update, a watchdog fires renderingFinished after 15 s so the host does not wait forever; any new update cancels the previous watchdog.
        clearTimeout(this.wd);
        if (runRenderingUntilComplete(this.host.eventService, o, () => this.render(o)) === "pending") this.wd = window.setTimeout(() => this.host.eventService.renderingFinished(o), RENDER_WATCHDOG_MS);
        if (!this.lsDone) this.lsTry();
    }

    /** Returns true when all data is drawn (no pending segment). */
    private render(o: VisualUpdateOptions): boolean {
        // Table mapping (lets the model sort the whole data with applyCustomSort) is converted to categorical shape; if a categorical is received (old files, simulator) it is used as is.
        // Service read mode: column drag and color rules work immediately but are lost on reopen. Desktop is not counted (its read mode has not been measured).
        this.ro = (o as unknown as { viewMode?: number }).viewMode === 0 && !(((this.host as unknown as { hostEnv?: number }).hostEnv ?? 0) & 4);
        const dv = o.dataViews?.[0], tv = categoricalOfTable(dv?.table), sp0 = splitTotals((tv || dv?.categorical) as powerbi.DataViewCategorical | undefined), pr = promoteTotals(sp0.c), sp = { tot: [...sp0.tot, ...pr.tot], names: [...sp0.names, ...pr.names] }, c = pr.c; this.tableMode = !!tv; this.vcTot = new Set(pr.names);   // promoteTotals: a visual calculation total in the Values field.
        if (dv) {   // The order the host actually sorted by, compared with the order requested.
            this.srtNow = (dv.metadata?.columns || []).filter(m => m.sort).sort((a, b) => (a.sortOrder ?? 0) - (b.sortOrder ?? 0)).map(m => m.queryName + ":" + m.sort).join(",");
            if (this.sortWant !== null && this.srtNow === this.sortWant) { this.sortWant = null; clearTimeout(this.sortTimer); if (this.cols.length) this.paintStatus(); }
            if (this.sortFail && this.srtNow === this.sortFailWant) { this.sortFail = false; this.paintStatus(); }   // The host resent the same data: the shortcut path skips redrawing the status bar, so repaint it here.
        }
        {   // Totals field: match by name first (totalsFor).
            const hv = Array.from((c?.values || []) as ArrayLike<powerbi.DataViewValueColumn>);
            const tf = sp.tot.length ? totalsFor(hv.map(v => v.source.displayName), sp.names, sp.tot) : { vals: [], src: [] }, tk = tf.vals.length ? hv.map(v => v.source.queryName || v.source.displayName) : [];
            if (JSON.stringify([tf.vals, tf.src, tk]) !== JSON.stringify([this.modelTot, this.modelTotSrc, this.modelTotKey])) { this.modelTot = tf.vals; this.modelTotSrc = tf.src; this.modelTotKey = tk; this.paintTotal(); }
        }
        this.settings = dv ? this.fss.populateFormattingSettingsModel(MtSettings, dv) : new MtSettings(); const objs = dv?.metadata?.objects as never, lk = applyPreset(lookOf(this.settings), objs); showLook(this.settings, lk, objs); this.applyLook(lk, dv?.metadata?.objects);
        // Constant-color slots per measure in the Format pane: built on every update from the columns the host sends. Placed before the loading shortcut, otherwise editing the pane during loading makes the slots disappear.
        // slices[0] = color-rule slot; each measure then has two slots (background, text) starting at slices[1].
        { const mv = (c?.values || []) as powerbi.DataViewValueColumn[], colorOf0 = (o0: unknown, p: string) => ((o0 as Record<string, Record<string, { solid?: { color?: string } }>> | undefined)?.cf?.[p]?.solid?.color) || "";
          this.settings.cf.setMeasures(mv.map(v => ({ key: v.source.queryName || v.source.displayName, name: v.source.displayName })));
          // Light header switch per column (all fields, rows and values), read from each column's own objects like the colors above.
          const all = [...((c?.categories || []) as powerbi.DataViewCategoryColumn[]).map(k => k.source), ...mv.map(v => v.source)];
          const lightOf = (o0: unknown) => (o0 as Record<string, Record<string, unknown>> | undefined)?.header?.light === true;
          this.settings.header.setColumns(all.map(x => ({ key: x.queryName || x.displayName, name: x.displayName, light: lightOf(x.objects) })), T("Visual_header_light", "Light text"));
          const lt = all.filter(x => lightOf(x.objects)).map(x => x.queryName || x.displayName), ltj = lt.join("\u0001");
          if (ltj !== this.lightJ) { this.lightJ = ltj; this.lightCols = new Set(lt); if (this.table && this.cols.length) this.build(); }
          // Roll up per value column (Format > Totals): Auto keeps what Power BI says (sum for summed columns, none for a DAX measure); Sum, Min, Max or None override it for group headers and the total row.
          const rollOf = (o0: unknown) => { const r = (o0 as Record<string, Record<string, unknown>> | undefined)?.totals?.roll; return r === "sum" || r === "min" || r === "max" || r === "none" ? r : "auto"; };
          this.settings.totals.setMeasures(mv.map(v => ({ key: v.source.queryName || v.source.displayName, name: v.source.displayName, roll: rollOf(v.source.objects) })), T("Visual_totals_roll", "Roll up"));
          const ro = new Map<string, string>(); for (const v of mv) { const r = rollOf(v.source.objects); if (r !== "auto") ro.set(v.source.queryName || v.source.displayName, r); }
          const roj = JSON.stringify([...ro]); if (roj !== this.rollJ) { this.rollJ = roj; this.rollOver = ro; if (this.cols.length) { this.applyRollOver(); this.refresh(); this.paintTotal(); } }
          this.settings.cf.slices.forEach((s, k) => { if (k === 0) return; const v = mv[(k - 1) >> 1]; const c0 = colorOf0(v?.source.objects, (k - 1) % 2 ? "fontColor" : "backColor"); if (c0) (s as unknown as { value: { value: string } }).value = { value: c0 }; });
          // Constant per-column colors are always read from this update (by query name), not from the data set held by the chain guard (keep returns the old set's column headers, which lack the new colors).
          const cc = new Map<string, { cb: string; cfc: string }>();
          for (const v of mv) { const cb = colorOf0(v.source.objects, "backColor"), cfc = colorOf0(v.source.objects, "fontColor"); if (cb || cfc) cc.set(v.source.queryName || v.source.displayName, { cb, cfc }); }
          const ccj = JSON.stringify([...cc]); if (ccj !== this.cfConstJ) { this.cfConstJ = ccj; this.cfConst = cc; if (this.table && this.cols.length) this.paintBody(true); } }
        // Data beyond the first 30,000 rows: request the following ranges as merged chunks until no segment remains. If the host refuses, the cap was hit and the user must be told the data is incomplete.
        // Request once per received chunk (new dataView or changed row count), not on every update that carries the same data (resize, state save).
        // On Desktop, calling it 4, 10 or 16 times leaves the same result, so the call count does not matter; refreshHostData has no effect and is not used.
        // replay = redraw from the same data set (column drag-reorder) without requesting more data or changing the load state.
        const replay = this.replay; this.replay = false; this.beyondOn = lk.beyond;
        const seg = !!dv?.metadata?.segment, v0 = c?.categories?.[0]?.values, nRaw = v0?.length ?? 0, same = !!dv && dv === this.lastDv;
        const newSeg = !same || nRaw !== this.lastN; this.lastDv = dv; this.lastN = nRaw;
        let asked: boolean | null = null;
        // Prevents mixing data sets: if the host resends the start of the same set, the complete existing set is used; if chunks of an old set arrive for the wrong set, the existing set is used or the chunks are assembled correctly (chain.ts).
        const op = (o as unknown as { operationKind?: number }).operationKind;
        const shape = c?.categories?.length ? [...c.categories.map(k => k.source.queryName || k.source.displayName), ...(c.values || []).map(v => v.source.queryName || v.source.displayName)].join("|") + "#" + (dv?.metadata?.columns || []).filter(m => m.sort).map(m => m.queryName + ":" + m.sort + "/" + (m.sortOrder ?? "")).join(",") : "";   // The model's sort order changed (Sort by): this is a new data set, not a continuation of the old one.
        let eff: Eff | null = null;
        if (replay) eff = this.lastEff;
        else if (c?.categories?.length && lk.beyond) {
            // Above the 100 MB cap the host sends only the new chunks (fetchMoreData(false)) and the visual accumulates them itself with SegAcc. Only values are kept (no host identity) to save memory.
            const lmi = ((dv as unknown as { table?: { lastMergeIndex?: number } })?.table?.lastMergeIndex) ?? ((dv?.categorical as unknown as { lastMergeIndex?: number })?.lastMergeIndex);
            const ks = c.categories.map(k => ({ source: k.source, values: k.values }) as unknown as powerbi.DataViewCategoryColumn);
            const vs0 = ((c.values || []) as powerbi.DataViewValueColumn[]).map(v => ({ source: v.source, values: v.values, highlights: v.highlights, objects: v.objects }) as unknown as powerbi.DataViewValueColumn);
            const r = this.acc.feed(ks, vs0, op, lmi, shape), w = this.acc.view();
            if (r.added || r.reset) this.dlog(`A ${r.reset ? "reset" : "add"} +${r.added} n=${w.n} lmi=${lmi ?? "-"}`);
            eff = { cats: w.cats, vals: w.vals, n: w.n, complete: !seg, how: "acc" };
        }
        else if (c?.categories?.length) { if (this.acc.n) this.acc.clear(); eff = this.chain.feed(c.categories, (c.values || []) as powerbi.DataViewValueColumn[], seg, op, shape); }
        // The configured cap (toolbar.loadCap) is reached: request no more. If loading stopped at the cap and the user raises it, continue immediately even though the data set is the same.
        // Count from the set actually held (eff.n), not the raw chunk: after a Format-pane edit the host resends the first 30,000 rows while the held set is already at the cap.
        // Counting the raw chunk used to trigger another request; the next chunk was ordered differently (duplicate Code values make the in-group order unstable) and was appended, exceeding the cap.
        const nHave = Math.max(nRaw, eff && (eff.how === "keep" || eff.how === "acc" || eff.how === "fix") ? eff.n : 0), wasCap = this.capSet; this.capN = lk.loadCap;
        // A new set (op 0) starts at the first chunk. If the host resends the start of the same set (Format edit) while the chain still holds the long set (keep), nHave is already large, so no more is requested.
        if (!replay && op === 0) { this.lazyN = 0; this.chunkN = 0; }
        if (!replay && seg && this.lazyN === 0) this.lazyN = Math.max(1, nRaw);
        if (!replay && seg && this.chunkN === 0) this.chunkN = Math.max(1, nRaw);   // Size of the first chunk of a set, kept separate from lazyN (lazyN grows on scroll or Load all, so it must not stand in for this).
        // The cap is a maximum: do not request a chunk that would exceed it (chunk size is estimated from the first chunk of the set, chunkN).
        const capHit = !!seg && capReached(nHave, lk.loadCap, this.chunkN);
        const lazyHit = !!seg && lk.lazy && nHave >= this.lazyN, wasLazy = this.lazySet && !lk.lazy;
        if (seg && !capHit && !lazyHit && (newSeg || wasCap || wasLazy) && !replay) { asked = this.host.fetchMoreData(!lk.beyond); this.fmCalls++; this.dlog(`F call#${this.fmCalls} ok=${asked ? 1 : 0}`); }
        if (!replay) {
            if (!seg || eff?.complete) this.loadSt = eff && !eff.complete ? "partial" : "complete";
            else if (asked === false || capHit || lazyHit) this.loadSt = "limit";
            else if (asked === true || this.loadSt === "complete" || this.loadSt === "partial") this.loadSt = "loading";
            this.capSet = this.loadSt === "limit" && capHit;
            this.lazySet = this.loadSt === "limit" && lazyHit && !capHit && asked !== false;
            if (this.pendExport && this.loadSt !== "loading") { this.pendExport = false; window.setTimeout(() => this.exportCsv(), 0); }   // Fully loaded (or cap reached), so continue the export.
            if (this.lazySet) this.lazyAt = performance.now();   // A scroll event caused by drawing a new set (table still at the bottom) does not count as the user scrolling.
        }
        if (eff && eff.how !== "host") this.dlog(`G ${eff.how} n=${eff.n} complete=${eff.complete ? 1 : 0}`);
        { const k0 = c?.categories, nn = k0?.length ? k0[0].values.length : 0, cell = (i: number) => k0 ? k0.slice(0, 3).map(k => String(k.values[i] ?? "").slice(0, 14)).join("/") : "";
          const jf0 = (o as unknown as { jsonFilters?: unknown[] }).jsonFilters, ms = (dv?.metadata?.objects?.mtState?.json as string) || "";
          this.dlog(`U#${++this.dseq} op=${(o as unknown as { operationKind?: number }).operationKind ?? "-"} ty=${o.type} n=${nn} seg=${dv?.metadata?.segment ? 1 : 0} f=${this.loadSt} tb=${tv ? tv.how : "-"} sf=${dv?.metadata?.objects?.general?.selfFilter ? 1 : 0}${this.selfOn ? (this.sfSeen ? "s" : "w") : ""} jf=${jf0 ? jf0.length + ":" + canonOf(jf0).slice(0, 40) : "u"} ms=${ms ? ms.length + ":" + (/"search":"([^"]*)"/.exec(ms)?.[1] ?? "") : "-"} first=${nn ? cell(0) : ""} last=${nn ? cell(nn - 1) : ""} ${this.selfT0 ? "st=" + ((Date.now() - this.selfT0) / 1000).toFixed(1) + " " : ""}srt=${(dv?.metadata?.columns || []).filter(m => m.sort).map(m => m.queryName + ":" + m.sort + "/" + (m.sortOrder ?? "-")).join(",") || "none"}`);
          { // Records whether the host sends whole-data totals; written only to the diagnostic log, nothing leaves the visual.
            const dvx = dv as unknown as { table?: { totals?: unknown[] }; matrix?: { rows?: { root?: { children?: unknown[]; values?: unknown } } }; single?: { value?: unknown } } | undefined;
            const ag = (dv?.metadata?.columns || []).map(m => (m as unknown as { aggregates?: unknown }).aggregates ? m.queryName + "=" + JSON.stringify((m as unknown as { aggregates?: unknown }).aggregates) : "").filter(Boolean).join(" ");
            const mr = dvx?.matrix?.rows?.root;
            this.dlog(`T tot=${dvx?.table?.totals ? JSON.stringify(dvx.table.totals).slice(0, 120) : "-"} agg=${ag.slice(0, 160) || "-"} mx=${mr ? (mr.children?.length ?? 0) + ":lv" + ((dvx?.matrix as { rows?: { levels?: unknown[] } } | undefined)?.rows?.levels?.length ?? "-") + ":st" + ((mr.children?.[0] as { isSubtotal?: boolean } | undefined)?.isSubtotal ?? "-") + ":" + JSON.stringify(mr.values ?? (mr.children?.[0] as { values?: unknown } | undefined)?.values ?? null).slice(0, 160) + " last:" + ((mr.children?.[(mr.children?.length ?? 1) - 1] as { isSubtotal?: boolean } | undefined)?.isSubtotal ?? "-") : "-"} sg=${dvx?.single ? JSON.stringify(dvx.single.value) : "-"} dvs=${o.dataViews?.length ?? 0} mc=${dv?.metadata?.columns?.length ?? "-"}/${(dv?.metadata?.columns || []).filter(m => m.roles?.rows).length}`);
          }
          // fx colors in table mapping: logs how many per-row objects the host sent, their shape, and the cf rules held by the file; recorded only when loading finishes.
          if (tv && this.loadSt !== "loading") { const cf = dv?.metadata?.objects?.cf; this.dlog(`C ob=${tv.objRows}/${tv.n} first=${tv.objFirst || "-"} cf=${cf ? JSON.stringify(cf).slice(0, 160) : "-"}`); } }
        // No rows yet. Rows fields bound (metadata lists them) = the model query is still running (DirectQuery can take minutes): say so instead of the "drag columns" landing page.
        if (!c?.categories?.length) { const busy = (dv?.metadata?.columns || []).some(m => m.roles?.rows); this.closeMenu(); this.snap = null; this.gen++; this.cols = []; this.n = 0; this.wrap.replaceChildren(busy ? el("div", "empty land", T("Msg_waitModel", "Waiting for data from the model")) : this.landing()); this.status.textContent = ""; return this.loadSt !== "loading"; }
        // Segments remain and the host accepted the fetch command: data arrives as accumulating chunks (reprocessing every chunk would cost about n squared / 30,000 in total), so do the minimum and show only the number of rows loaded so far,
        // then process fully once, when complete or at the cap (no half-computed numbers). A table already drawn stays until the new data is complete.
        if (this.loadSt === "loading") { this.lite = true; this.status.textContent = T("Msg_loadingRows", "Loaded {0} rows", n0(eff && eff.how === "acc" ? eff.n : c.categories[0].values.length)) + " " + T("Msg_loading", "(loading more)");
            // A bookmark that restores a page-wide filter while unfiltered data starts loading: hand the filter to the model from the first chunk instead of waiting to hit the cap.
            const jc0 = this.jfCanon, sfNow = !!dv?.metadata?.objects?.general?.selfFilter, lost = this.noteSf(sfNow); this.syncFromHost(o, false); if (this.jfCanon !== jc0 || lost) this.reconcileSelf(sfNow); return false; }
        this.lastEff = eff; this.lastO = o;
        let cats = eff!.cats, vals = eff!.vals;
        // Conditional formatting (fx): one slot per measure in the pane. Colors come from two places: (1) per-row rules values[j].objects[i], (2) a constant per-column color values[j].source.objects.
        type Fill = { solid?: { color?: string } } | undefined;
        const colorOf = (o: unknown, p: string) => { const f = (o as Record<string, Record<string, Fill>> | undefined)?.cf?.[p]; return f?.solid?.color || ""; };
        // An update with identical data (resize, theme, Format pane) must not rebuild the table, close menus or reset the scroll position. Every field is compared by value, not by o.type alone,
        // because the type the host sends when the Format pane is edited is uncertain. Format-pane dependent parts (colors, size, row height) are already handled in applyLook above.
        // A filter on this table's own model (general.selfFilter) that the host holds (reopened report, bookmark) counts as on; if the host clears it, it counts as off.
        const sfHost = this.sfHost = !!dv?.metadata?.objects?.general?.selfFilter, sfSt0 = `${this.selfOn}:${this.sfSeen}`;
        this.noteSf(sfHost);
        if (sfHost && !this.selfOn) { this.selfOn = true; this.selfCanon = "host"; } else if (!sfHost && this.selfOn && this.selfCanon === "host") { this.selfOn = false; this.selfCanon = ""; }
        const vj0 = (dv?.metadata?.objects?.mtViews?.json as string) || ""; if (!this.viewsSent.includes(vj0)) this.repViews = vj0;
        const vj = this.lsViews ?? vj0;
        // A value we wrote ourselves that is not the latest means the host returned it late (like mtState staleSaved): do not overwrite the list with it, otherwise a view that was just saved would be lost.
        const vStale = this.viewsSent.includes(vj) && vj !== this.viewsSent[this.viewsSent.length - 1];
        if (vj !== this.viewsJson && !vStale) { this.viewsJson = vj; this.views = parseViews(vj); }
        let saved0 = (dv?.metadata?.objects?.mtState?.json as string) || ""; if (!this.mineState.has(saved0)) this.repState = saved0;
        if (saved0 && saved0 === this.lastJson) this.stAck = true;   // The host returned the latest version.
        const forced = !!this.lsForce; if (forced) { saved0 = this.lsForce; this.lsForce = ""; }   // One-shot: state from the browser, or fall back to the report's own.
        // A restore we issue ourselves must bypass the stale-value guard (the report's state is already in known and would be dropped).
        const saved = saved0 && !forced && this.staleSaved(saved0) ? "" : saved0;
        if (saved0 && !saved) this.dlog("S stale mtState ignored");   // An old version we wrote ourselves came back late: not a restore.
        // User-dragged column order: a new state from the host (file open, bookmark) uses its order. Columns are swapped at the source, so everything after (row ids, fx colors, highlights, widths) follows the same order.
        if (saved && saved !== this.lastJson) this.order = orderOfState(saved);
        const qk = (k: { source: powerbi.DataViewMetadataColumn }) => k.source.queryName || k.source.displayName;
        cats = applyOrder<powerbi.DataViewCategoryColumn>(cats, qk, this.order); vals = applyOrder<powerbi.DataViewValueColumn>(vals, qk, this.order);
        const desc: ColDesc[] = [...cats.map(k => ({ meta: JSON.stringify([k.source.queryName, k.source.displayName, k.source.format, !!k.source.type?.dateTime, 0]), values: k.values as unknown[] })),
            ...vals.map(v => ({ meta: JSON.stringify([v.source.queryName, v.source.displayName, v.source.format, !!v.source.type?.dateTime, 1, v.source.expr, v.source.objects]), values: v.values as unknown[], hl: v.highlights as unknown[] | undefined, rowObjs: (v as { objects?: unknown[] }).objects, fm: (v as { formats?: unknown[] }).formats }))];
        // The per-chunk accumulator appends to the same array (same reference, longer), so the row count must be compared as well.
        if (this.snap && this.loadSt === this.lastFetch && !(saved && saved !== this.lastJson) && cats[0].values.length === this.n && sameColDescs(this.snap, desc)) {
            const w0 = this.widths; this.measure();
            if ((this.widths !== w0 && this.widths.join("|") !== w0.join("|")) || this.effFreeze() !== this.fz) { this.scrollWant = [this.wrap.scrollTop, this.wrap.scrollLeft]; this.build(); this.refresh(); } else if (this.cw.on && this.colWinMoved()) this.repaintCols(); else this.paintBody(false);   // a wider visual can bring undrawn columns on screen
            // Data unchanged in every value: the status text must still follow a change in load or model-filter state (the host echoing our selfFilter with the same rows, e.g. a search that matches nothing, used to leave "asking the model to filter" on screen).
            if (this.lite || sfSt0 !== `${this.selfOn}:${this.sfSeen}`) { this.lite = false; this.paintStatus(); }
            this.syncFromHost(o, false); this.reconcileSelf();
            return true;
        }
        this.closeMenu();
        this.n = cats[0].values.length; this.nCat = cats.length;
        // Date columns arrive as ISO UTC text; convert to Date first (fmt uses local time). Other column types keep their value.
        const vs = (src: powerbi.DataViewMetadataColumn, a: powerbi.PrimitiveValue[]) => (src.type?.dateTime ? a.map(x => asDate(x as Col["values"][number])) : a) as Col["values"];
        // Type announced by Power BI (used when a column has no non-empty value to inspect, e.g. a filter result with 0 rows).
        const kd = (src: powerbi.DataViewMetadataColumn): Col["kind"] => src.type?.dateTime ? "date" : src.type?.numeric || src.type?.integer ? "num" : src.type?.text ? "text" : undefined;
        const cols: Col[] = [...cats.map(k => ({ name: k.source.displayName, format: k.source.format, isMeasure: false, values: vs(k.source, k.values), kind: kd(k.source), url: !!k.source.type?.misc?.webUrl })),
            // Group totals can be computed locally only for Sum, Count, Min and Max of a column (judged from expr, not queryName). Model measures may not be additive, so a dash is shown instead.
            ...vals.map(v => ({ name: v.source.displayName, format: v.source.format, formats: (v as { formats?: (string | null)[] }).formats, isMeasure: true, values: vs(v.source, v.values), kind: kd(v.source), url: !!v.source.type?.misc?.webUrl, ...aggOf(v.source.expr, vs(v.source, v.values)) }))];
        const ck = [...cats.map(k => k.source.queryName || k.source.displayName), ...vals.map(v => v.source.queryName || v.source.displayName)];
        let keepScroll = !!this.snap;   // Data changed but the structure is the same (rows added by a new segment): keep the scroll position. Column structure changed or table state restored from storage: go back to the top.
        const colsChanged = ck.join("|") !== this.colKeys.join("|"), wasPagePushed = this.pagePushed;
        if (colsChanged) {
            keepScroll = false;
            // Adding, removing or inserting columns: sort, filters and grouping of the surviving columns are kept, matched by queryName like loadView; columns that disappeared are dropped.
            const lv = this.colKeys.length ? loadView(saveView(this.colKeys, this.view, this.groups, this.freeze, this.userW, this.hidden, this.order), ck) : null;
            if (lv) { this.view = lv.view; this.groups = lv.groups; this.freeze = lv.freeze; this.userW = lv.widths; this.hidden = lv.hidden; } else { this.view.filters.clear(); this.view.sorts = []; this.groups = []; this.userW = new Map(); this.hidden = new Set(); }
            this.widths = []; this.collapsed.clear();
        }
        // Table state stored in the visual's properties (saved file, bookmark): if it differs from the one in use, restore it.
        if (saved && saved !== this.lastJson) {
            const lv = loadView(saved, ck);
            if (lv) { this.view = lv.view; this.groups = lv.groups; this.freeze = lv.freeze; this.userW = lv.widths; this.hidden = lv.hidden; this.wCols = null; this.collapsed.clear(); this.q.value = lv.view.search; keepScroll = false; this.reSelf = true; }
            this.lastJson = saved; this.remember(saved);
        }
        this.colKeys = ck; this.cols = cols; this.applyRollOver();
        // Sort order held by the host (our applyCustomSort, the ... Sort by menu, bookmarks): the table's arrow and sort follow it; if the host stops sorting after we had followed it, clear ours.
        if (this.tableMode) {
            const hs = hostSortsOf(dv?.metadata?.columns as { queryName?: string; sort?: number; sortOrder?: number }[] | undefined, ck);
            if (hs.length) { this.hostKey = JSON.stringify(hs); if (this.hostKey !== JSON.stringify(this.view.sorts)) { this.view.sorts = hs; this.dlog(`O host sort ${hs.map(x => ck[x.col] + (x.dir > 0 ? "+" : "-")).join(",")}`); } this.hostSort = true; }
            else if (this.hostSort) { this.hostSort = false; this.hostKey = ""; this.view.sorts = []; }
        }
        this.hl = vals.some(v => v.highlights) ? vals.map(v => (v.highlights as (number | null)[]) || []) : null;
        this.hlRow = this.hl ? Array.from({ length: this.n }, (_, i) => this.hl!.some(h => h[i] !== null && h[i] !== undefined)) : null;
        this.cats = cats;
        this.cf = vals.map(v => {
            // Per-row colors (categorical fx); constant per-column colors live in cfConst, and color rules win over constant colors. Table mode has no per-row objects, so no array is allocated.
            const objs = (v as { objects?: unknown[] }).objects, bg: string[] = [], fg: string[] = [];
            if (objs) for (let i = 0; i < this.n; i++) { const o = objs[i]; bg.push(colorOf(o, "backColor")); fg.push(colorOf(o, "fontColor")); }
            return { bg, fg };
        });
        this.calcRules();
        // SelectionIds are created on demand (click, page filter, tooltip, context menu, matching host ids), not for every row on every update. A new data generation clears everything bound to the old one.
        this.gen++; this.idCache = new Array<ISelectionId | undefined>(this.n); this.sidx = null; this.snap = desc; this.lastFetch = this.loadSt;
        for (const [ci, set] of [...this.view.filters]) if (ci >= this.nCat || !set.size) this.view.filters.delete(ci);
        this.freeze = Math.min(this.freeze, this.nCat);
        if (keepScroll) this.scrollWant = [this.wrap.scrollTop, this.wrap.scrollLeft];
        this.lite = false; this.measure(); this.build(); this.refresh();
        this.syncFromHost(o, true); this.reconcileSelf();
        // Page-wide filter sent before the columns changed: if a filter remains, resend it with the new data's ids; if all were cleared, also clear the host-held selection so other visuals are not left filtered with no indicator.
        if (colsChanged && wasPagePushed) {
            if (this.viewActive()) this.pushPage();
            else { this.selRows = new Set(); this.clearPush(); this.paintSel(); }
        }
        this.schedulePrebuild();
        return true;
    }

    /**
     * After loading completes, use browser idle time (requestIdleCallback, a few ms per slice) to prepare the distinct-value index and rank of every column ahead of time,
     * so the first sort, group or menu open is as fast as the second without slowing the first load. New data cancels the previous job. Skipped below 20,000 rows (computing on click is instant). The prebuilt index is capped at 200 MB.
     */
    private schedulePrebuild() {
        this.pbCancel?.(); this.pbCancel = null;
        if (this.n < PREBUILD_MIN_ROWS) return;
        const idx = this.sx(), gen = this.gen; idx.startPrebuild(PREBUILD_MAX_BYTES);
        type Dl = { timeRemaining(): number };
        const w = window as unknown as { requestIdleCallback?: (cb: (d: Dl) => void, o?: { timeout: number }) => number; cancelIdleCallback?: (h: number) => void };
        let h = 0, dead = false;
        const tick = (dl?: Dl) => {
            if (dead || this.gen !== gen || this.sidx !== idx) return;
            if (!idx.prebuildStep(dl ? Math.min(12, dl.timeRemaining()) : 12)) next();
        };
        const next = () => { h = w.requestIdleCallback ? w.requestIdleCallback(tick, { timeout: 1500 }) : window.setTimeout(() => tick(), 30); };
        this.pbCancel = () => { dead = true; if (w.requestIdleCallback && w.cancelIdleCallback) w.cancelIdleCallback(h); else clearTimeout(h); };
        next();
    }

    /** SelectionId of row r, created on first use and remembered until the next data generation. */
    private idAt(r: number): ISelectionId {
        let id = this.idCache[r];
        if (!id) { id = this.idCache[r] = this.idBuilder(r).createSelectionId(); }
        return id;
    }
    /** Row id in table mode (per-row identity the converter stored in the row columns) or categorical mode (all row columns). */
    private idBuilder(r: number): powerbi.visuals.ISelectionIdBuilder {
        const b = this.host.createSelectionIdBuilder();
        if (this.tableMode && this.cats.length) { const k = this.cats[0] as unknown as { identity?: unknown[]; identityFields?: unknown[] }; if (!k.identity) return b;   /* Over-cap mode keeps no identity. */ return b.withTable({ columns: [], identity: k.identity, identityFields: k.identityFields } as unknown as powerbi.DataViewTable, r); }
        let x = b; for (const k of this.cats) x = x.withCategory(k, r); return x;
    }
    private sx(): SearchIndex { return this.sidx || (this.sidx = new SearchIndex(this.cols, this.n)); }

    /** Fixed column widths (measured from the header plus a 300-row sample) so the table does not jitter during virtual scrolling. */
    /** Resize handle on the right edge of a column header: drag to resize (the table follows live), the width is remembered on release; double-click restores the auto-measured width. */
    private resizer(ci: number, col: HTMLElement): HTMLElement {
        const rz = el("span", "rz"); rz.title = T("Msg_resizeTip", "Drag to resize, double-click to reset"); rz.setAttribute("aria-hidden", "true");   // Mouse-only handle: its tooltip must not join the header's spoken name.
        rz.addEventListener("click", (e) => e.stopPropagation());
        rz.addEventListener("pointerdown", (e) => {
            e.stopPropagation(); e.preventDefault();
            const x0 = e.clientX, w0 = this.widths[ci], t0 = this.tableW() - w0;
            const wOf = (x: number) => Math.round(Math.min(COL_W_MAX, Math.max(COL_W_MIN, w0 + x - x0)));
            const move = (ev: PointerEvent) => { const w = wOf(ev.clientX); col.style.width = w + "px"; this.table.style.width = (t0 + w) + "px"; };
            const up = (ev: PointerEvent) => {
                window.removeEventListener("pointermove", move); window.removeEventListener("pointerup", up);
                const w = wOf(ev.clientX); if (w === w0) return;
                this.userW.set(this.colKeys[ci], w); this.wCols = null; this.relayout();
            };
            window.addEventListener("pointermove", move); window.addEventListener("pointerup", up);
        });
        rz.addEventListener("dblclick", (e) => { e.stopPropagation(); if (this.userW.delete(this.colKeys[ci])) { this.wCols = null; this.relayout(); } });
        return rz;
    }
    /** Drag a column header onto another in the same group (row column onto row column, number onto number) to swap their order; the order is remembered in mtState. */
    private dragHead(th: HTMLElement, i: number) {
        const key = this.colKeys[i], meas = i >= this.nCat; th.draggable = true;
        th.addEventListener("dragstart", (e) => {
            if ((e.target as HTMLElement).closest?.(".rz, .hb, input")) { e.preventDefault(); return; }
            // A private type, not text/plain: inputs (search boxes) would accept the column name as typed text (seen on a phone).
            this.dragKey = key; e.dataTransfer?.setData("application/x-mt-col", key); if (e.dataTransfer) e.dataTransfer.effectAllowed = "move"; th.classList.add("dragging");
        });
        th.addEventListener("dragend", () => { this.dragKey = ""; th.classList.remove("dragging"); });
        const ok = () => !!this.dragKey && this.dragKey !== key && (this.colKeys.indexOf(this.dragKey) >= this.nCat) === meas;
        th.addEventListener("dragover", (e) => { if (!ok()) return; e.preventDefault(); th.classList.add("dropto"); });
        th.addEventListener("dragleave", () => th.classList.remove("dropto"));
        th.addEventListener("drop", (e) => { th.classList.remove("dropto"); if (!ok()) return; e.preventDefault(); const from = this.dragKey; this.dragKey = ""; this.reorder(from, key); this.roNote(); });
    }
    private reorder(from: string, to: string) {
        const next = moveKey(this.colKeys, from, to); if (next.join("|") === this.colKeys.join("|") || !this.lastO) return;
        this.dlog(`O move ${from}>${to}`);
        this.order = next; this.snap = null; this.replay = true; this.render(this.lastO); this.persist();
    }

    /** Re-measure widths, rebuild header and rows keeping the scroll position, then remember the state. */
    /** Roll up chosen in the Format pane wins over what Power BI says; Auto keeps the column's own (rollAuto remembers it). */
    private applyRollOver() {
        this.cols.forEach((c, i) => {
            if (!c.isMeasure) return;
            const cc = c as Col & { rollAuto?: Col["roll"] | null }; if (cc.rollAuto === undefined) cc.rollAuto = c.roll ?? null;
            const o = this.rollOver.get(this.colKeys[i]);
            c.roll = o === "sum" || o === "min" || o === "max" ? o : o === "none" ? undefined : cc.rollAuto ?? undefined;
        });
    }
    /** Header menu button: a thin funnel when the column is filtered (ticks, its search box, or filter by color), else the triangle. Called on build and whenever the column search box changes. */
    private markHb(hb: HTMLElement, i: number) {
        // One button per header, like Excel: ▾ by default, the sort arrow (with its level when sorting by several columns) when sorted, the funnel when filtered, funnel and arrow together when both.
        const c = this.cols[i], filt = this.view.filters.has(i) || (this.view.cs?.get(i) || "").trim() !== "" || this.view.color?.f?.k === this.colKeys[i];
        const si = this.view.sorts.findIndex(x => x.col === i), arrow = si >= 0 ? (this.view.sorts[si].dir > 0 ? "▲" : "▼") + (this.view.sorts.length > 1 ? String(si + 1) : "") : "";
        const sig = (filt ? "f" : "") + arrow;
        if (hb.dataset.sig === sig && hb.childNodes.length) return;
        hb.dataset.sig = sig; hb.classList.toggle("on", filt); hb.classList.toggle("so", !!arrow);
        // Like Excel: the chevron (or the funnel when filtered) always says "menu"; a sorted column adds the arrow with a stem, plus its level when sorting by several columns.
        const parts: Node[] = [filt ? funnelIcon() : chevIcon()];
        if (arrow) { const sp = el("span", "srt"); sp.dataset.arrow = arrow; sp.appendChild(arrowIcon(this.view.sorts[si].dir > 0)); parts.push(sp); }
        hb.replaceChildren(...parts);
        const dir = si >= 0 ? ", " + (this.view.sorts[si].dir > 0 ? T("Msg_colSortedAsc", "sorted ascending") : T("Msg_colSortedDesc", "sorted descending")) : "";
        const lvl = si >= 0 && this.view.sorts.length > 1 ? T("Msg_sortLevel", "sort level {0} of {1}", String(si + 1), String(this.view.sorts.length)) : "";
        hb.setAttribute("aria-label", T("Msg_colMenu", "Filter and options for {0}", c.name) + (filt ? ", " + T("Msg_colFiltered", "filtered") : "") + dir + (lvl ? ", " + lvl : ""));
        const tip = [filt ? T("Msg_colFilteredTip", "This column is filtered") : "", si >= 0 ? (this.view.sorts[si].dir > 0 ? T("Msg_colSortedAsc", "sorted ascending") : T("Msg_colSortedDesc", "sorted descending")) + (lvl ? " (" + lvl + ")" : "") : ""].filter(Boolean).join(", ");
        if (tip) hb.title = tip; else hb.removeAttribute("title");
        // The level number shows only when the header has room for it (owner: show it if the length allows); otherwise the tooltip and the spoken label carry it.
        const th = hb.closest("th"), lvOn = !!arrow && this.view.sorts.length > 1 && this.lvFits(i);
        if (lvOn) hb.querySelector(".srt")?.appendChild(el("span", "lv", String(si + 1)));
        th?.classList.toggle("wide", !!arrow); th?.classList.toggle("wlv", lvOn);
        if (th) { if (si === 0) th.setAttribute("aria-sort", this.view.sorts[0].dir > 0 ? "ascending" : "descending"); else th.removeAttribute("aria-sort"); }   // ARIA allows one sorted header: the first sort level.
    }
    /** True when a header keeps its name clear of a button that holds chevron, arrow and level number: width minus left padding, the wider right padding (12 px + 3.5em) and the bold name. */
    private lvFits(i: number): boolean {
        if (!this.hdCv) this.hdCv = document.createElement("canvas").getContext("2d");
        const fs = this.fs, w = this.widths[i] ?? 0;
        if (!this.hdCv) return false;
        this.hdCv.font = `600 ${fs}px ${this.rootFf}`;
        return w - 6 - (12 + 3.5 * fs) - this.hdCv.measureText(this.cols[i].name).width >= 0;
    }
    /** Width of a column search hint in the box's font (the box draws at 0.9167 of the table text size). */
    private hintW(s: string): number {
        if (!this.hintCv) { this.hintCv = document.createElement("canvas").getContext("2d"); this.hintFont = ""; }
        const f = `${this.fs * 0.9167}px ${this.rootFf}`;
        if (this.hintCv && f !== this.hintFont) { this.hintCv.font = f; this.hintFont = f; }
        return this.hintCv ? this.hintCv.measureText(s).width : s.length * this.fs * 0.55;
    }
    /** Clear every filter MT owns (tick lists, column search boxes, table search, filter by color) and update the model and the page; filters of the report or page are untouched. */
    private clearMtFilters() {
        this.view.filters.clear(); this.view.cs?.clear(); this.view.search = ""; this.q.value = ""; if (this.view.color?.f) this.setColor("f", null);
        if (this.cols.length) { this.build(); this.refresh(); this.pushPage(); }
        this.pushSelf();
    }
    /** Number of MT's own filters in use, for the Clear filters button. */
    private mtFilterCount(): number {
        let n = this.view.filters.size + (this.view.search.trim() ? 1 : 0) + (this.view.color?.f ? 1 : 0);
        for (const v of (this.view.cs || new Map<number, string>()).values()) if (v.trim()) n++;
        return n;
    }
    private relayout() { this.scrollWant = [this.wrap.scrollTop, this.wrap.scrollLeft]; this.measure(); this.build(); this.paintBody(true); this.paintTotal(); this.persist(); }

    private measure() {
        // Re-measured whenever a new data set arrives: Desktop's first update has no rows yet, and a width remembered from it would clip all later text.
        // Unchanged data measures to the same widths, so the table does not jitter. Scrolling does not pass through here.
        if (this.widths.length === this.cols.length && this.wFs === this.fs && this.wCols === this.cols) return;
        this.wFs = this.fs; this.wCols = this.cols; const fs = this.fs;
        // Measure with the font size from the Format pane (re-measure when it changes, otherwise text is clipped); the maximum bound scales proportionally.
        // Measure with the same font stack the table draws with: a lone "Segoe UI" falls back to a different font for Thai than the drawn stack, and headers came out too narrow.
        const ff = this.rootFf = getComputedStyle(this.root).fontFamily || "\"Segoe UI\", Tahoma, sans-serif", cv = document.createElement("canvas").getContext("2d"); if (cv) cv.font = `${fs}px ${ff}`;
        const w = (s: string) => cv ? cv.measureText(s).width : s.length * fs * 0.6;
        // Measured rows: the first 300 plus the longest text of each column (widthSamples), otherwise long text deep in the data is clipped.
        const hw = (s: string) => { if (!cv) return s.length * fs * 0.66; cv.font = `600 ${fs}px ${ff}`; const r = cv.measureText(s).width; cv.font = `${fs}px ${ff}`; return r; };   // headers are drawn bold
        // Header room: 6 px left padding, right padding for the menu button with room for the chevron plus the sort arrow (a sorted header shows both, like Excel), a few px spare; reserved for every column so sorting does not squeeze the name against the button.
        // The Total row (and group totals, which are never larger for a sum) can be much longer than any single value (Qty 1 to 999 over 100,000 rows), so measure it too.
        const totText = (c: Col, ci: number): string => {
            if (!c.isMeasure || !this.showTotal) return "";
            const k = this.modelTotKey.indexOf(this.colKeys[ci]), mv = k >= 0 ? this.modelTot[k] : null;
            let t = typeof mv === "number" ? fmt(mv, totalFormat(c)) : "";
            if (c.roll === "sum") { const a = new Acc(); for (let i = 0; i < this.n; i++) { const v = c.values[i]; if (typeof v === "number") a.add(v); } const u = fmt(a.v, totalFormat(c)); if (u.length > t.length) t = u; }
            return t;
        };
        this.widths = this.cols.map((c, ci) => { let x = hw(c.name) + 20 + 3 * fs; const tt = totText(c, ci); if (tt) x = Math.max(x, hw(tt) + 16); for (const i of widthSamples(c.values.slice(0, this.n), 300)) x = Math.max(x, w(fmt(c.values[i], cellFormat(c, i))) + 16); return Math.round(Math.min(Math.max(x, 56), 320 * fs / 12)); });
        // A width the user set by dragging (remembered in mtState) overrides the auto-measured one.
        this.widths = this.widths.map((x, i) => this.userW.get(this.colKeys[i]) ?? x);
    }

    /** Number of columns actually frozen: the user's setting (this.freeze), but only while their total width stays under about half the visual, otherwise the remaining columns cannot be scrolled into view. A lone first column may take up to 70%. */
    private effFreeze(): number {
        const want = Math.min(this.freeze, this.nCat), W = this.root.clientWidth || this.wrap.clientWidth; if (!W || !want) return want;
        let sum = 0, k = 0;
        for (let i = 0; i < want; i++) { sum += this.vw(i); if (sum > W * 0.5 && !(i === 0 && sum <= W * 0.7)) break; k++; }
        return k;
    }

    private lefts(): number[] { const out: number[] = []; let s = 0; for (let i = 0; i < this.cols.length; i++) { out.push(s); s += this.vw(i); } return out; }
    /** Visible width of each column (hidden = 0) and the table's total width. */
    private vw(i: number): number { return this.hidden.has(this.colKeys[i]) || this.cfSrc.has(i) ? 0 : (this.widths[i] || 0); }
    /** Columns that only supply colors to "from" rules: drawn collapsed, like a field used only for conditional formatting. */
    private cfSrc = new Set<number>();
    private tableW(): number { let s = 0; for (let i = 0; i < this.widths.length; i++) s += this.vw(i); return s; }

    /** Wide tables draw only the columns on screen (plus frozen ones and a few either side); the cells of the other columns are replaced by spacer cells that span them,
     *  so the browser lays out about forty rows of twenty cells instead of forty rows of every column. Narrow tables draw every column as before. */
    private colWinFor(): [number, number] {
        const n = this.cols.length, L = this.lefts(), x0 = this.wrap.scrollLeft, x1 = x0 + (this.wrap.clientWidth || 1200);
        let c0 = this.fz; while (c0 < n && L[c0] + this.vw(c0) <= x0) c0++;
        let c1 = c0; while (c1 < n && L[c1] < x1) c1++;
        return [Math.max(this.fz, c0 - VCOL_BUF), Math.min(n, c1 + VCOL_BUF)];
    }
    /** True when the columns now on screen are no longer all drawn (the window then moves to them). */
    private colWinMoved(): boolean {
        const [a, b] = this.colWinFor(), core0 = Math.min(b, a + VCOL_BUF), core1 = Math.max(a, b - VCOL_BUF);
        if (core0 >= this.cw.c0 && core1 <= this.cw.c1) return false;
        this.cw.c0 = a; this.cw.c1 = b; return true;
    }
    /** Columns drawn in a row: frozen ones, then the window; null = a spacer for the columns skipped there. */
    private drawnCols(): Array<number | [number, number]> {
        const n = this.cols.length; if (!this.cw.on) return Array.from({ length: n }, (_, i) => i);
        const out: Array<number | [number, number]> = [], c0 = Math.max(this.fz, this.cw.c0), c1 = Math.max(c0, Math.min(n, this.cw.c1));
        for (let i = 0; i < this.fz && i < n; i++) out.push(i);
        if (c0 > this.fz) out.push([this.fz, c0]);
        for (let i = c0; i < c1; i++) out.push(i);
        if (c1 < n) out.push([c1, n]);
        return out;
    }
    /** Spacer cells covering columns a to b; split because a cell spans at most 1,000 columns. */
    private spacers(tag: "td" | "th", a: number, b: number): HTMLElement[] {
        const out: HTMLElement[] = [];
        for (let i = a; i < b; i += 1000) { const c = el(tag, "vsp") as HTMLTableCellElement; c.colSpan = Math.min(1000, b - i); out.push(c); }
        return out;
    }
    /** Redraw headers, rows and the total row for a new column window, keeping a focused search box. */
    private repaintCols() {
        if (!this.table) return;
        const ae = document.activeElement as HTMLInputElement | null, csF = ae && ae.classList?.contains("cs") && this.wrap.contains(ae) ? { k: ae.dataset.k || "", s: ae.selectionStart, e: ae.selectionEnd } : null;
        const L = this.lefts(), [tr, csr] = this.headRows(L), th = this.table.tHead!;
        th.replaceChildren(tr); if (csr) th.appendChild(csr);
        if (csr) { const h = tr.getBoundingClientRect().height; if (h) csr.querySelectorAll("th").forEach(t => { (t as HTMLElement).style.top = h + "px"; }); }
        this.paintBody(true);
        if (csF && csr) { const x = Array.from(csr.querySelectorAll<HTMLInputElement>("input.cs")).find(q => q.dataset.k === csF.k); if (x) { x.focus({ preventScroll: true }); try { x.setSelectionRange(csF.s, csF.e); } catch { /* type=search may refuse */ } } }
    }

    private build() {
        // Rebuilding the header (new data set after a filter) makes a search box that is being typed in lose focus; remember the focused box and its cursor position and restore them to the new box of the same column.
        const ae = document.activeElement as HTMLInputElement | null, csF = ae && ae.classList?.contains("cs") && this.wrap.contains(ae) ? { k: ae.dataset.k || "", s: ae.selectionStart, e: ae.selectionEnd } : null;
        this.fz = this.effFreeze();
        this.table = el("table"); this.table.style.width = this.tableW() + "px";
        // Hidden = the whole column is collapsed with visibility:collapse on col (cells, header and total row; colSpan adjusts by itself).
        const cg = el("colgroup"); this.widths.forEach((w, i) => { const c = el("col"); c.style.width = w + "px"; if (this.hidden.has(this.colKeys[i]) || this.cfSrc.has(i)) c.style.visibility = "collapse"; cg.appendChild(c); }); this.table.appendChild(cg);
        this.cw.on = this.cols.length > VCOL_MIN; if (this.cw.on) { const [a, b] = this.colWinFor(); this.cw.c0 = a; this.cw.c1 = b; }
        this.cg = cg; const L = this.lefts(), [tr, csr] = this.headRows(L), thead = this.table.createTHead(); thead.appendChild(tr);
        if (csr) thead.appendChild(csr);
        this.tbody = this.table.createTBody(); this.tbody.addEventListener("click", (e) => this.onBodyClick(e)); this.tbody.addEventListener("contextmenu", (e) => this.onBodyCtx(e)); this.tfoot = this.table.createTFoot(); this.wrap.replaceChildren(this.table); this.win = [-1, -1];
        if (csr) { const h = tr.getBoundingClientRect().height; if (h) csr.querySelectorAll("th").forEach(t => { (t as HTMLElement).style.top = h + "px"; }); }
        if (csF && csr) { const n = Array.from(csr.querySelectorAll<HTMLInputElement>("input.cs")).find(x => x.dataset.k === csF.k); if (n) { n.focus({ preventScroll: true }); try { n.setSelectionRange(csF.s, csF.e); } catch { /* Some browsers do not allow setSelectionRange on type=search. */ } } }
    }

    /** Column header row (and the search row when on) for the drawn columns. */
    private headRows(L: number[]): [HTMLTableRowElement, HTMLTableRowElement | null] {
        const tr = el("tr");
        for (const d of this.drawnCols()) {
            if (Array.isArray(d)) { tr.append(...this.spacers("th", d[0], d[1])); continue; }
            const i = d, c = this.cols[i], th = el("th"); if (c.isMeasure) th.classList.add("n"); if (this.lightCols.has(this.colKeys[i])) th.classList.add("lt");
            if (i < this.fz) { th.classList.add("fz"); th.style.left = L[i] + "px"; if (i === this.fz - 1) th.classList.add("fzl"); }
            const lab = el("span", "lab", c.name); const s = this.view.sorts.findIndex(x => x.col === i);
            th.appendChild(lab); th.setAttribute("aria-label", c.name);   // Spoken name = column name only (the menu button inside keeps its own name); sort direction is aria-sort, set in markHb.
            th.title = (c.agg ? T("Msg_aggTip", "Aggregation: {0}", c.agg) + (c.roll ? "" : " " + T("Msg_noRoll", "(group totals cannot be added up)")) + "\n" : "") + T("Msg_sortTip", "Click to sort, Shift+click to sort by several columns");
            th.addEventListener("click", (e) => { if ((e.target as HTMLElement).closest(".hb, .rz")) return; this.toggleSort(i, e.shiftKey); });
            th.appendChild(this.resizer(i, this.cg!.children[i] as HTMLElement));
            // A filtered column (ticks, its search box, or filter by color) shows a thin funnel instead of the triangle, like Excel; same tone as the other header icons.
            const hb = el("button", "hb"); hb.dataset.ci = String(i);
            hb.addEventListener("click", (e) => { e.stopPropagation(); this.openMenu(i, th); });
            th.appendChild(hb); this.markHb(hb, i); tr.appendChild(th);   // marked after it joins the header: markHb also widens the header (class wide) for a sorted column
            this.dragHead(th, i);
        }
        return [tr, this.csOn ? this.csRow(L) : null];
    }

    /**
     * Search row under the column headers: each box filters only its own column; all boxes are ANDed together and with the whole-table search.
     * Numbers: >=100, <5, 10..20; dates: >=01/01/2026, 01/01/2026..31/03/2026; anything else means "contains". Measure columns have no box (they cannot filter the whole page).
     * Typing filters the table (debounced like the whole-table search) and sends the page-wide filter 400 ms after typing stops.
     */
    private csRow(L: number[]): HTMLTableRowElement {
        const tr = el("tr", "csr");
        for (const d of this.drawnCols()) {
            if (Array.isArray(d)) { tr.append(...this.spacers("th", d[0], d[1])); continue; }
            const i = d, c = this.cols[i], th = el("th"); if (i < this.fz) { th.classList.add("fz"); th.style.left = L[i] + "px"; if (i === this.fz - 1) th.classList.add("fzl"); }
            // The placeholder text in the box looks at only the first 2,000 values (the header is rebuilt on every sort click, so it must not walk a million rows).
            if (!c.isMeasure) {
                const kind = colKindOf(c, 2000), inp = el("input", "cs"); inp.type = "search"; inp.value = this.view.cs?.get(i) || ""; inp.dataset.k = this.colKeys[i] || String(i);
                // The hint must fit the box: a narrow column gets the shortest example that fits (the full syntax stays in the tooltip), never a clipped one.
                const hints = kind === "num" ? [T("Msg_csNum", ">=100 or 10..20"), ">=100"] : kind === "date" ? [T("Msg_csDate", ">=01/01/2026")] : [T("Msg_csText", "contains")];
                inp.placeholder = hints.find(h => this.hintW(h) <= (this.widths[i] || 0) - 16) || "";
                inp.setAttribute("aria-label", T("Msg_csLabel", "Search column {0} only", c.name)); inp.title = T("Msg_csTip", "Searches this column only. Text accepts =word (whole value, fastest on large data) or word* (starts with). Numbers accept >=100 <5 10..20 and dates accept >=01/01/2026 or 01/01/2026..31/03/2026");
                inp.addEventListener("click", (e) => e.stopPropagation());
                inp.addEventListener("input", () => {
                    if (!this.view.cs) this.view.cs = new Map();
                    if (inp.value.trim()) this.view.cs.set(i, inp.value); else this.view.cs.delete(i);
                    const hb0 = this.table?.querySelector(`thead .hb[data-ci="${i}"]`); if (hb0) this.markHb(hb0 as HTMLElement, i);   // the funnel follows the search box at once
                    clearTimeout(this.csTimer);
                    if (this.n > SEARCH_DEBOUNCE_MIN) this.csTimer = window.setTimeout(() => this.refresh(), SEARCH_MS); else this.refresh();
                    clearTimeout(this.qTimer); this.qTimer = window.setTimeout(() => this.pushPage(), 400);
                    if (this.bigMode()) { clearTimeout(this.selfTimer); this.selfTimer = window.setTimeout(() => this.pushSelf(), 700); }
                });
                th.appendChild(inp);
            }
            tr.appendChild(th);
        }
        return tr;
    }

    private toggleSort(i: number, add: boolean) {
        const s = this.view.sorts, k = s.findIndex(x => x.col === i);
        if (!add) this.view.sorts = k >= 0 && s.length === 1 ? (s[0].dir > 0 ? [{ col: i, dir: -1 }] : []) : [{ col: i, dir: 1 }];
        else if (k < 0) s.push({ col: i, dir: 1 }); else if (s[k].dir > 0) s[k].dir = -1; else s.splice(k, 1);
        this.sortChanged();
    }
    /** After view.sorts changed from the header or the column menu: incomplete data (or data the model was previously asked to sort) in table mode lets the model sort the whole data and send the top rows in that order; the rows already loaded are sorted locally in the meantime. */
    private sortChanged() {
        if (this.tableMode && (this.loadSt === "limit" || this.loadSt === "partial" || this.hostSort)) this.sortHost();
        this.build(); this.refresh();
    }

    private sortHost() {
        const d = this.view.sorts.map(x => ({ queryName: this.colKeys[x.col], sortDirection: x.dir > 0 ? powerbi.SortDirection.Ascending : powerbi.SortDirection.Descending }));
        this.dlog(`O sort ${d.map(x => x.queryName + (x.sortDirection === powerbi.SortDirection.Ascending ? "+" : "-")).join(",") || "[]"}`);
        try { this.host.applyCustomSort({ sortDescriptors: d }); this.hostSort = d.length > 0; } catch (e) { this.dlog("O sort error " + String(e)); return; }
        // Service drops sort commands sent while the page is opening (no new data arrives and the sort stays pending); Desktop does not. If data sorted as requested is not seen within 3 s, the command is resent (see armSortCheck).
        this.sortWant = d.map(x => x.queryName + ":" + x.sortDirection).join(","); this.sortTry = 0; this.sortFail = false; this.armSortCheck(d); this.paintStatus();
    }
    private armSortCheck(d: { queryName: string; sortDirection: powerbi.SortDirection }[]) {
        clearTimeout(this.sortTimer);
        this.sortTimer = window.setTimeout(() => {
            if (this.sortWant === null || this.srtNow === this.sortWant) { const was = this.sortWant !== null; this.sortWant = null; if (was && this.cols.length) this.paintStatus(); return; }
            // Resent every 3 s, up to 20 times (about 60 s); if still unanswered, the status bar warns that the model has not sorted, so the arrow is not misleading.
            // A 50-million-row model on Premium Per User took about 23 s to answer, so 30 s left too little room for larger models; resending did not slow the answer.
            if (++this.sortTry > 20) { this.dlog("O sort no reply"); this.sortFailWant = this.sortWant; this.sortWant = null; this.sortFail = true; this.paintStatus(); return; }
            this.dlog(`O sort retry#${this.sortTry}`);
            try { this.host.applyCustomSort({ sortDescriptors: d }); } catch (e) { this.dlog("O sort error " + String(e)); return; }
            this.armSortCheck(d);
        }, 3000);
    }

    /** Color of each row as chosen (color rules evaluated by the visual itself); null for a column with no rules. */
    private colorArr(p: ColorPick): string[] | null { const ci = this.colKeys.indexOf(p.k), rc = ci >= 0 ? this.cfR[ci] : undefined; return rc ? (p.font ? rc.fg : rc.bg) : null; }
    /** Excel-style filter and sort by color on the loaded rows: filter keeps the rows of that color, sort moves them first; the original order inside each part is kept. */
    private applyColorView() {
        const cl = this.view.color; if (!cl) return;
        if (cl.f) { const a = this.colorArr(cl.f), w = cl.f.color; this.rows = this.rows.filter(i => ((a && a[i]) || "") === w); }
        if (cl.s) { const a = this.colorArr(cl.s), w = cl.s.color, top: number[] = [], rest: number[] = []; for (const i of this.rows) (((a && a[i]) || "") === w ? top : rest).push(i); this.rows = top.concat(rest); }
    }
    private setColor(kind: "f" | "s", p: ColorPick | null) {
        const c = { ...(this.view.color || {}) }; if (p) c[kind] = p; else delete c[kind];
        this.view.color = c.f || c.s ? c : undefined;
    }
    private colorChips(): HTMLElement[] {
        const cl = this.view.color, out: HTMLElement[] = []; if (!cl) return out;
        const nm = (p: ColorPick) => { const ci = this.colKeys.indexOf(p.k); return ci >= 0 ? this.cols[ci].name : p.k; };
        const sw = (p: ColorPick) => { const d = el("span", "sw" + (p.color ? "" : " none")); if (p.color) d.style.background = p.color; return d; };
        const part = this.loadSt === "limit" || this.loadSt === "partial";
        for (const kind of ["f", "s"] as const) {
            const p = cl[kind]; if (!p) continue;
            const ch = el("button", "chip");
            ch.append(el("span", "", kind === "f" ? T("Msg_chipColor", "{0}: color", nm(p)) + " " : T("Msg_chipColorSort", "{0}: color on top", nm(p)) + " "), sw(p), el("span", "", p.color ? (p.font ? " " + T("Msg_fontColor", "(font)") : "") : " " + T("Msg_noColor", "No color")), el("span", "", " ×"));
            ch.title = kind === "f" ? T("Msg_colorFiltTip", "Filter by color on the loaded rows") + (part ? " " + T("Msg_colorPart", "Data is not fully loaded") : "") : T("Msg_colorSortTip", "Sort by color on the loaded rows");
            ch.addEventListener("click", (e) => { e.stopPropagation(); this.setColor(kind, null); this.refresh(); if (kind === "f") this.pushPage(); });
            out.push(ch);
        }
        return out;
    }
    /** Filter by color: a color that comes from a single rule and can be written as a condition goes into the box under the column header (the model filters all the data and bookmarks can restore it); otherwise the loaded rows are filtered. */
    private filterByColor(ci: number, color: string, font: boolean) {
        const k = this.colKeys[ci], t = colorAsCond(this.cfRuleList, ci, color, font);
        const inp = t !== null && this.csOn && !this.cols[ci].isMeasure ? Array.from(this.root.querySelectorAll<HTMLInputElement>("input.cs")).find(x => x.dataset.k === k) : undefined;
        this.closeMenu();
        if (inp && t !== null) { if (this.view.color?.f?.k === k) this.setColor("f", null); inp.value = t; inp.dispatchEvent(new Event("input")); this.dlog(`K color cs ${k} ${t}`); return; }
        this.setColor("f", { k, color, font }); this.dlog(`K color rows ${k} ${color || "none"}${font ? " font" : ""}`); this.refresh(); this.pushPage();
    }
    /** Color-pick row in the column menu (shown when the column has color rules and real colors appear in the loaded rows). */
    private colorMenu(ci: number, btn: (t: string, f: () => void, cls?: string) => HTMLButtonElement): HTMLElement[] {
        const rc = this.cfR[ci]; if (!rc) return [];
        const all = Array.from({ length: this.n }, (_, i) => i), out: HTMLElement[] = [], k = this.colKeys[ci];
        for (const font of [false, true]) {
            if (font ? rc.gfg : rc.gbg) continue;   // A color scale gives a different color to almost every row: nothing sensible to list.
            const tl = colorTally(rc, all, font), used = [...tl].filter(([c]) => c !== "").sort((a, b) => b[1] - a[1]);
            if (!used.length) continue;
            const opts = (tl.get("") || 0) > 0 ? [...used, ["", tl.get("") || 0] as [string, number]] : used;
            const row = (lab: string, act: (color: string) => void, cls: string) => {
                const d = el("div", "mcl " + cls); d.append(el("span", "mcll", lab));
                for (const [color, cnt] of opts) {
                    const b = btn("", () => act(color), "mb csw"); const s = el("span", "sw" + (color ? "" : " none")); if (color) s.style.background = color;
                    b.append(s, el("span", "cnt", n0(cnt))); b.title = (color || T("Msg_noColor", "No color")) + " " + n0(cnt); b.setAttribute("aria-label", lab + " " + (color || T("Msg_noColor", "No color"))); d.appendChild(b);
                }
                return d;
            };
            const ch = font ? T("Msg_byFont", "font color") : T("Msg_byFill", "fill color");
            out.push(row(T("Msg_sortByColor", "Sort {0} on top", ch), (color) => { this.setColor("s", { k, color, font }); this.closeMenu(); this.refresh(); }, "s"),
                row(T("Msg_filterByColor", "Filter by {0}", ch), (color) => this.filterByColor(ci, color, font), "f"));
        }
        return out;
    }

    /** Value range of each numeric column in the visible rows (data bar); empty when data bars are off. */
    private calcBars() { this.barRng = this.bars ? this.cols.map(c => c.isMeasure ? barRange(c.values, this.rows) : null) : []; }

    private refresh() {
        if (!this.cols.length) return;   // landing page: no columns to filter or draw
        // A pasted value with different case (k001) uses the key of the real value (K001) once it has loaded, otherwise the table filters down to 0 rows.
        for (const [c, set] of this.view.filters) if (c < this.nCat) remapCase(set, this.sx().colIx(c).u);
        // The model's sort already matches the arrow: use the model's order and do not sort again locally (it already handles case, collation and ties).
        const keepHost = this.hostSort && this.hostKey === JSON.stringify(this.view.sorts) && !this.view.sorts.some(x => this.view.orders?.has(x.col));   // a custom order cannot be sent to the model, so a column that has one is always sorted here
        this.rows = visibleRows(this.cols, this.n, keepHost ? { ...this.view, sorts: [] } : this.view, this.sx()); this.applyColorView(); this.calcBars();
        this.items = groupItems(this.cols, this.rows, this.groups, this.collapsed, this.cols.map((c, i) => c.isMeasure ? i : -1).filter(i => i >= 0), this.view.sorts, this.sx());
        this.paintStatus();
        const hid = this.colKeys.filter(k => this.hidden.has(k)).length;
        // A hidden column that still has a filter or box text keeps filtering and says so on its chip (the search box is collapsed together with the column).
        const hidF = this.colKeys.some((k, i) => this.hidden.has(k) && (this.view.filters.has(i) || ((this.view.cs || new Map<number, string>()).get(i) || "").trim() !== ""));
        const hidChip = hid ? [(() => { const ch = el("button", "chip", T("Msg_hiddenChip", "{0} hidden columns ×", n0(hid)) + (hidF ? " " + T("Msg_hiddenFiltered", "(filtered)") : "")); ch.title = T("Msg_hiddenTip", "Show all hidden columns"); ch.addEventListener("click", (e) => { e.stopPropagation(); this.hidden.clear(); this.wCols = null; this.relayout(); this.refresh(); }); return ch; })()] : [];
        this.chips.replaceChildren(...hidChip, ...[...this.view.filters].map(([ci, set]) => {
            const ch = el("button", "chip", set.has(NOT_KEY) ? T("Msg_chipNot", "{0}: excluding {1} values ×", this.cols[ci].name, n0(set.size - 1)) : T("Msg_chip", "{0}: {1} values ×", this.cols[ci].name, n0(set.size))); ch.title = T("Msg_chipTip", "Clear this column filter");
            ch.addEventListener("click", (e) => { e.stopPropagation(); this.view.filters.delete(ci); this.build(); this.refresh(); this.pushPage(); }); return ch;
        }));
        this.chips.append(...this.colorChips());
        // One button clears all of MT's own filters (column boxes have no chip, and on a phone clearing box by box is slow); shown only while something filters.
        const nf = this.mtFilterCount();
        if (nf > 0) { const ca = el("button", "chip clr", T("Msg_clearFilters", "Clear filters ({0})", n0(nf))); ca.title = T("Msg_clearFiltersTip", "Clear every filter of this table (boxes under the headers, ticks, color, table search). Filters of the report and page stay."); ca.addEventListener("click", (e) => { e.stopPropagation(); this.dlog("R clear button"); this.clearMtFilters(); }); this.chips.append(ca); }
        const gb = (t: string, f: () => void, cls = "chip g") => { const b = el("button", cls, t); b.addEventListener("click", (e) => { e.stopPropagation(); f(); this.refresh(); }); return b; };
        this.gbar.replaceChildren(...(this.groups.length ? [el("span", "gl", T("Msg_groupBy", "Group by:")),
            ...this.groups.map(ci => gb(this.cols[ci].name + " ×", () => { this.groups = this.groups.filter(x => x !== ci); this.collapsed.clear(); })),
            gb(T("Msg_collapseAll", "Collapse all"), () => this.collapsed.collapseAll(), "mb"),
            gb(T("Msg_expandAll", "Expand all"), () => this.collapsed.expandAll(), "mb")] : []));
        this.paintBody(true); this.paintTotal();
        this.persist();
    }

    /** The data hit the cap and a column search box has text, but the model is not filtering yet (bookmark applied, or a report opened with search text saved): send it to the model. */
    private reconcileSelf(sfNow?: boolean) {
        // The host returned a view (bookmark) while our selfFilter is still in place: bookmarks do not store the previous selfFilter (e.g. the blocking filter), so the two disagree on every row; send the returned view's filter instead.
        // Skipped when the selfFilter has been held by the host since the file opened (resending the same one repeats a heavy query on open in DirectQuery).
        if (this.reSelf) { this.reSelf = false; if (this.selfOn && this.selfCanon !== "host" && JSON.stringify(this.selfNow()) !== this.selfCanon) { this.dlog("S self restore"); this.pushSelf(); return; } }
        // Filter-before-display mode: if the model has no filter yet, send the blocking filter immediately (do not wait to hit the cap).
        if (this.requireF && !this.selfOn && !(sfNow ?? this.sfHost)) { this.dlog("S self block"); this.pushSelf(); return; }
        // sfNow = called while loading (the page-wide filter held by the host just changed); can send at once if the host does not yet hold this update's selfFilter.
        if (this.selfOn || (sfNow ?? this.sfHost) || (sfNow === undefined && this.loadSt !== "limit" && this.loadSt !== "partial")) return;
        if (this.selfNow().length) { this.dlog("S self reconcile"); this.pushSelf(); }
    }
    /** Big-data mode: Power BI sent incomplete data, or the model is currently filtering. */
    /** Request one more chunk (scroll near the end, or Load more); if the host refuses (100 MB cap), the data stays incomplete as before. */
    private loadMore(all = false) {
        if (!this.lazySet || this.loadSt !== "limit") return;
        this.lazyN = all ? Number.MAX_SAFE_INTEGER : this.n + 1; this.lazySet = false;
        const ok = this.host.fetchMoreData(!this.beyondOn); this.fmCalls++; this.dlog(`F more#${this.fmCalls} ok=${ok ? 1 : 0}`);
        this.loadSt = ok ? "loading" : "limit"; this.paintStatus();
    }
    private bigMode(): boolean { return this.loadSt === "limit" || this.loadSt === "partial" || this.selfOn; }
    /** Send the column search boxes to the model so it filters this table itself (general.selfFilter); no sendable condition = clear. */
    /**
     * The host dropped our selfFilter itself (e.g. a bookmark of the current state; bookmarks do not store selfFilter): it was seen in objects after sending and then vanished, so clear the state and let reconcile send it again. Returns true when the drop was just noticed.
     * Not yet seen after sending (an update the host has not echoed) does not count as dropped.
     */
    private noteSf(sf: boolean): boolean {
        if (sf) { this.sfSeen = true; return false; }
        if (!this.selfOn || !this.sfSeen) return false;
        this.dlog("S self lost"); this.selfOn = false; this.selfCanon = ""; this.sfSeen = false; return true;
    }
    /** Filter that makes the model filter this table, built from the column search boxes (when open) and the tick-list filters. */
    /** block = add the blocking filter of filter-before-display mode when there is no condition yet (selfFilter only; it must not go page-wide, or other visuals go blank). */
    private selfNow(block = true) {
        if (!this.cols.length) return [];
        const sf = selfFiltersOf(this.cols, this.colKeys, this.csOn ? this.view : { ...this.view, cs: new Map() }, this.sx(), this.routeCol());
        if (block && this.requireF && !sf.length) { const b = blockFilterOf(this.cols, this.colKeys); if (b) return [b]; }
        return sf;
    }
    private blocked(): boolean { return this.requireF && this.cols.length > 0 && !selfFiltersOf(this.cols, this.colKeys, this.csOn ? this.view : { ...this.view, cs: new Map() }, this.sx(), this.routeCol()).length; }
    /** Whole-table search with incomplete data: if the term is found in the loaded rows in only one text column, let the model search all the data on that column.
     *  The column is chosen once per search term (remembered by column name) and not re-chosen when the filtered data returns, otherwise the chosen column changes with the filter result and the sends never stop. */
    private routeCol(): number {
        const q = this.view.search.trim();
        if (!q) { this.routeQ = ""; this.routeK = ""; return -1; }
        if (q !== this.routeQ) {
            if (!(this.loadSt === "limit" || this.loadSt === "partial" || this.selfOn) || !this.cols.length) return -1;
            this.routeQ = q; const c = searchRouteOf(this.cols, this.nCat, this.sx(), q); this.routeK = c >= 0 ? this.colKeys[c] : "";
        }
        return this.routeK ? this.colKeys.indexOf(this.routeK) : -1;
    }
    private pushSelf() {
        const sf = this.selfNow(), canon = JSON.stringify(sf);
        if (canon === this.selfCanon || (!sf.length && !this.selfOn)) return;
        this.dlog(`S self ${sf.length ? sf.map(f => f.target.column + ":" + ("conditions" in f ? f.conditions.map(c => c.operator + "=" + c.value).join("&") : f.operator + "=" + f.values.length + "v " + f.values.slice(0, 3).join(","))).join(" | ") : "clear"}`); this.selfT0 = Date.now();   // Log the whole condition without truncating it.
        try {
            if (sf.length) this.host.applyJsonFilter((sf.length === 1 ? sf[0] : sf) as unknown as powerbi.IFilter, "general", "selfFilter", powerbi.FilterAction.merge);
            else this.host.applyJsonFilter(null as unknown as powerbi.IFilter, "general", "selfFilter", powerbi.FilterAction.remove);
        } catch (e) { this.dlog("S self error " + String(e)); return; }
        this.selfOn = sf.length > 0; this.selfCanon = sf.length ? canon : ""; this.sfSeen = false;
        if (this.cols.length) this.paintStatus();   // Show immediately that the model is filtering (the label used to change only when new data arrived, and meanwhile only the loaded rows filtered locally were visible).
    }

    /** Color rules from the Color rules field become per-column row colors; recomputed when the data or the rules change. */
    private calcRules() {
        const r = parseColorRules(this.cfRules, this.cols); this.cfBad = r.bad; this.cfRuleList = r.rules; this.cfSrc = new Set(colorSources(r.rules));
        this.cfR = r.rules.length ? ruleColors(r.rules, this.cols, this.n) : [];
        if (r.rules.length || r.bad.length) this.dlog(`R rules=${r.rules.length} bad=${r.bad.length}${r.bad.length ? " " + r.bad[0].slice(0, 60) : ""}`);
    }

    private paintStatus() {
        const k = this.hlRow ? this.rows.filter(i => this.hlRow![i]).length : -1, ng = this.items.filter(x => x.g && x.level === 0).length;
        this.status.textContent = T("Msg_status", "Showing {0} of {1} rows", n0(this.rows.length), n0(this.n)) + (this.groups.length ? " " + T("Msg_inGroups", "in {0} groups", n0(ng)) : "") + (k >= 0 ? " " + T("Msg_hl", "{0} highlighted", n0(k)) : "")
            + (this.loadSt === "loading" ? " " + T("Msg_loading", "(loading more)") : this.loadSt === "limit" && this.lazySet ? " " + T("Msg_lazyMore", "Scroll to the bottom to load more") : this.loadSt === "limit" ? " ⚠ " + (this.capSet ? T("Msg_capSet", "Loaded up to the row limit set in Format ({0} rows)", n0(this.capN)) : T("Msg_limit", "Data incomplete, Power BI row limit reached")) : this.loadSt === "partial" ? " ⚠ " + T("Msg_partial", "Data incomplete, Power BI did not send all rows") : "")
            + (this.blocked() ? " " + T("Msg_needFilter", "Type a filter under a column header to start showing data") : "")
            + (this.selfOn && !this.blocked() ? " " + (this.sfSeen ? T("Msg_selfOn", "(filtered in the model by the column filters)") : T("Msg_selfWait", "(asking the model to filter)")) : "")   // Sent but not yet returned by the host: waiting.
            + (this.view.search.trim() && (this.bigMode() || this.routeK) ? " " + (this.routeCol() >= 0 ? T("Msg_searchRoute", "The search box searches all data in column {0}", this.cols[this.routeCol()].name) : this.rows.length === 0 ? T("Msg_searchNone", "The search term was not found in the loaded rows") : T("Msg_searchLocal", "The search term is in several columns, only loaded rows are searched")) : "")   // Not found at all (distinct from the label for found in several columns).
            + (this.loadSt === "limit" || this.loadSt === "partial" ? (this.csOn ? " " + T("Msg_bigHint", "Search all data with the boxes under the column headers") : "") + (this.view.sorts.length ? " " + (this.hostSort ? T("Msg_sortModel", "sorted by the model across all data") : T("Msg_bigSort", "To sort all data use the visual's ... menu then Sort by")) : "") : "")
            + (this.cfBad.length ? " ⚠ " + T("Msg_cfBad", "Color rule not understood: {0}", this.cfBad[0] + (this.cfBad.length > 1 ? " (+" + (this.cfBad.length - 1) + ")" : "")) : "");
        if (this.sortWant !== null) this.status.append(" " + T("Msg_sortPending", "(sorting all data in the model…)"));   // Service with a visual calculation can wait 10 to 20 s; the visible rows are only the ones loaded so far.
        if (this.sortFail) this.status.append(" ⚠ " + T("Msg_sortNoReply", "The model has not sorted as clicked yet, click the header again"));
        this.status.classList.toggle("warn", (this.loadSt === "limit" && !this.lazySet) || this.loadSt === "partial" || this.cfBad.length > 0 || this.sortFail);
        if (this.loadSt === "limit" && this.lazySet) {   // Load everything (up to the cap) before grouping or CSV export so the result is complete.
            const b = el("button", "more", T("Msg_loadMore", "Load more")); b.addEventListener("click", (e) => { e.stopPropagation(); this.loadMore(); });
            const a = el("button", "more all", T("Msg_loadAll", "Load all")); a.title = T("Msg_loadAllTip", "Keep loading until complete or the row limit in Format, use before grouping or CSV export"); a.addEventListener("click", (e) => { e.stopPropagation(); this.loadMore(true); });
            this.status.append(" ", b, " ", a);
        }
    }

    /** Export the visible rows as CSV through downloadService (requires the ExportContent privilege, the admin setting Allow downloads from custom visuals, and a signed-in user on Desktop).
     *  The file is limited to 30 MB per the documentation; when export is not allowed, the reason is shown on screen, never silent. */
    private exportCsv() {
        // Data is waiting for scroll (only the first chunk loaded): load all of it first, then export automatically.
        if (this.lazySet && this.loadSt === "limit") {
            this.loadMore(true);   // a refused fetch (host cap) leaves loadSt at "limit": export the loaded rows now instead of waiting for an update that may never come, or that would start the download later unasked
            if ((this.loadSt as string) === "loading") { this.pendExport = true; this.pageNote.textContent = T("Msg_exportWait", "Loading all rows before export"); this.pageNote.classList.remove("warn"); return; }
        }
        const ds = this.host.downloadService, say = (m: string, warn = true) => { this.pageNote.textContent = m; this.pageNote.classList.toggle("warn", warn); };
        if (!ds) { say(T("Msg_noDl", "Power BI download service is not available here")); return; }
        ds.exportStatus().then(st => {
            const why = ["", T("Msg_dl1", "The visual did not declare the download privilege"), T("Msg_dl2", "Downloads are not available here, for example in the mobile app (on Power BI Desktop, sign in first)"), T("Msg_dl3", "Your admin has blocked downloads from custom visuals")][st as number];
            if (st !== powerbi.PrivilegeStatus.Allowed) { say(T("Msg_dlFail", "Cannot export: {0}", why || String(st))); return; }
            // Stop building as soon as the character count exceeds the cap (real bytes are never fewer than characters, so it is certain to exceed); do not build the whole block before checking. If the character count is within the cap, measure the real bytes as before.
            const shown = this.cols.filter((_, i) => !this.hidden.has(this.colKeys[i]) && !this.cfSrc.has(i));   // the columns on screen, like Export data > Data with current layout: not the ones the user hid, not color-source columns
            const csv = toCsvCapped(shown, this.rows, CSV_MAX_CHARS), part = this.loadSt === "limit" || this.loadSt === "partial", lazy0 = this.lazySet;   // Incomplete data: the file must say it contains only the loaded rows.
            if (csv === null) { say(T("Msg_tooBig", "File is {0} MB, over the 30 MB limit. Filter it down first", "30+")); return; }
            const mb = new Blob([csv]).size / 1048576;
            if (mb > 30) { say(T("Msg_tooBig", "File is {0} MB, over the 30 MB limit. Filter it down first", mb.toFixed(1))); return; }
            say(T("Msg_exporting", "Exporting {0} rows ({1} MB)", n0(this.rows.length), mb.toFixed(1)), false);
            return ds.exportVisualsContentExtended(csv, "MasterTable.csv", "csv", T("Msg_dlDesc", "Data from Master Table")).then(r => say(r && r.downloadCompleted ? T("Msg_exported", "Exported {0} rows", n0(this.rows.length)) + (part ? " ⚠ " + T("Msg_exportPartial", "incomplete data, only the loaded rows were exported") + (lazy0 ? " " + T("Msg_exportLazy", "Press Load all, then export again to get every row") : "") : "") : T("Msg_dlCancel", "Cancelled or download failed"), !(r && r.downloadCompleted) || part));
        }).catch(e => say(T("Msg_dlFail", "Cannot export: {0}", reasonOf(e))));   // a rejected download must not leave "Exporting" on screen or an unhandled rejection
    }

    private dlog(t: string) {
        this.dl.push(((Date.now() - this.dt0) / 1000).toFixed(1) + " " + t.replace(/[\u0000-\u001f]/g, "|")); if (this.dl.length > 150) this.dl.shift();
        if (this.dpane) this.dpane.textContent = this.dl.slice(-60).join("\n");
    }
    private toggleDiag() {
        if (this.dpane) { this.dpane.remove(); this.dpane = null; return; }
        const d = el("pre", "diag"); d.style.cssText = "position:absolute;left:0;right:0;bottom:0;max-height:55%;overflow:auto;margin:0;padding:4px;background:#fff;color:#000;font:10px/1.25 Consolas,monospace;z-index:50;border-top:2px solid #c00;white-space:pre-wrap;user-select:text";
        this.dpane = d; this.root.appendChild(d); this.dlog(`diag on rows=${this.n} fetch=${this.loadSt} calls=${this.fmCalls} view=${this.view.filters.size}f/${this.view.search}`);
    }
    /**
     * The mtState sent by the host differs from the one in use but is a value the visual has already seen or written in this session: an old value the host returned late, not a restore.
     * On Desktop an update that arrives with a filter can still carry an old value (without the search term) long after it was echoed; clearing the list on the latest echo would then restore that old value and empty the search box.
     * Desktop bookmarks do not restore mtState at all, so a value seen before is never a restore.
     * A value never seen before (file open, file saved by someone else) is restored normally.
     */
    // An old value we wrote ourselves counts as stale only while the host has not yet returned our latest version; once it has, an older value arriving later is a bookmark.
    // Otherwise a bookmark that holds a search term is discarded as stale (log "S stale mtState ignored"), leaving the search box and the table empty.
    private staleSaved(saved: string): boolean { return saved !== this.lastJson && this.known.has(saved) && !this.stAck; }   // No time window: an old value may arrive long after it was written; until the latest version is echoed it counts as stale, after that it is treated as a bookmark.
    private remember(j: string) { if (this.known.has(j)) this.known.delete(j); this.known.add(j); if (this.known.size > 300) this.known.delete(this.known.values().next().value as string); }
    /** Save the table state (sort, filters, search terms, grouping, freeze) to the mtState property, debounced 600 ms; unchanged = no write (persistProperties makes an update come back). */
    private persist() {
        if (!this.colKeys.length) return;
        clearTimeout(this.saveTimer);
        this.saveTimer = window.setTimeout(() => this.saveNow(), 600);
    }
    private saveNow() {
        this.saveTimer = 0;
        const j = saveView(this.colKeys, this.view, this.groups, this.freeze, this.userW, this.hidden, this.order);
        if (j === this.lastJson) return;
        this.dlog(`P ${j.length}:${(/"search":"([^"]*)"/.exec(j)?.[1] ?? "")}`);
        this.lastJson = j; this.remember(j); this.mineState.add(j); this.stAck = false;
        this.host.persistProperties({ merge: [{ objectName: "mtState", selector: null, properties: { json: j } }] });
        this.lsWrite();
    }

    /** Draw only the rows on screen plus a buffer; frozen columns use sticky left from the fixed widths.
     *  Scrolling a few rows at a time slides the window incrementally (remove rows that left the screen, add new rows at the entering end, keep the middle) instead of rebuilding the whole window every step; a long jump or a forced redraw (force) rebuilds the whole window. */
    /** Browsers cap an element's height (Chromium about 33.5 million px, Firefox about 17.9 million), so over MAX_BODY_PX of rows the body is drawn MAX_BODY_PX high and
     *  one pixel of scroll moves k pixels of rows (H = drawn height). The last scroll position maps exactly to the last rows: k = (full - view) / (H - view), view = body area between header and total row. */
    private vscale(N: number): { H: number; k: number } {
        const full = N * this.rh; if (full <= MAX_BODY_PX) return { H: full, k: 1 };
        const view = Math.max(this.rh, (this.wrap.clientHeight || 600) - (this.table?.tHead?.offsetHeight || 0) - (this.tfoot?.offsetHeight || 0));
        return { H: MAX_BODY_PX, k: (full - view) / (MAX_BODY_PX - view) };
    }

    private paintBody(force: boolean) {
        if (!this.tbody) return;
        const N = this.items.length, st = this.scrollWant ? this.scrollWant[0] : this.wrap.scrollTop, sc = this.vscale(N), v = st * sc.k;   // v = scroll position in full-height pixels
        const top = Math.max(0, Math.floor(v / this.rh) - BUF), vis = Math.ceil((this.wrap.clientHeight || 600) / this.rh) + BUF * 2;
        const a = Math.min(top, Math.max(0, N - 1)), b = Math.min(N, a + vis);
        // Compressed scroll: the drawn rows sit where the scroll position maps them, so both spacers change on every scroll even when the row window does not
        const padA = sc.k === 1 ? a * this.rh : Math.max(0, Math.round(st - (v - a * this.rh))), padB = sc.k === 1 ? (N - b) * this.rh : Math.max(0, sc.H - padA - (b - a) * this.rh);
        const kids = this.tbody.children;
        const setPad = (tr: Element, h: number) => { ((tr as HTMLElement).firstChild as HTMLElement).style.height = h + "px"; };
        if (!force && a === this.win[0] && b === this.win[1]) { if (sc.k !== 1 && kids.length > 1) { setPad(kids[0], padA); setPad(kids[kids.length - 1], padB); } return; }
        const prev = this.win; this.win = [a, b];
        const L = this.lefts();
        if (!force && !this.scrollWant && prev[0] >= 0 && a < prev[1] && b > prev[0] && kids.length === prev[1] - prev[0] + 2) {
            for (let r = prev[0]; r < a; r++) kids[1].remove();
            for (let r = prev[1]; r > b; r--) kids[kids.length - 2].remove();
            if (a < prev[0]) { const f = document.createDocumentFragment(); for (let r = a; r < prev[0]; r++) f.appendChild(this.makeRow(r, L)); kids[0].after(f); }
            if (b > prev[1]) { const f = document.createDocumentFragment(); for (let r = prev[1]; r < b; r++) f.appendChild(this.makeRow(r, L)); kids[kids.length - 1].before(f); }
            setPad(kids[0], padA); setPad(kids[kids.length - 1], padB);
        } else {
            const frag = document.createDocumentFragment();
            const pad = (h: number) => { const tr = el("tr", "pad"); const td = el("td"); td.colSpan = this.cols.length; td.style.height = h + "px"; tr.appendChild(td); return tr; };
            frag.appendChild(pad(padA));
            for (let r = a; r < b; r++) frag.appendChild(this.makeRow(r, L));
            frag.appendChild(pad(padB));
            this.tbody.replaceChildren(frag);
            if (this.scrollWant) { const w = this.scrollWant; this.scrollWant = null; this.wrap.scrollTop = w[0]; this.wrap.scrollLeft = w[1]; }   // A rebuilt table (new data generation) restores the old scroll position; this must happen after rows exist to give the scroll height.
        }
        this.paintSel(); this.paintKey();
    }

    /** Row of item r (data row or group header); click, context menu and collapse/expand are handled by delegated handlers on tbody (onBodyClick, onBodyCtx), not bound per row. */
    private makeRow(r: number, L: number[]): HTMLTableRowElement {
        const it = this.items[r];
        if (it.g) return this.groupRow(it, L, r);
        const i = (it as { g: false; i: number }).i, tr = el("tr", r % 2 ? "r z" : "r"); tr.dataset.i = String(i);
        for (const d of this.drawnCols()) {
            if (Array.isArray(d)) { tr.append(...this.spacers("td", d[0], d[1])); continue; }
            const ci = d, c = this.cols[ci], td = el("td"); if (c.isMeasure) td.classList.add("n"); if (this.cw.on) td.dataset.ci = String(ci);
            if (ci < this.fz) { td.classList.add("fz"); td.style.left = L[ci] + "px"; if (ci === this.fz - 1) td.classList.add("fzl"); }
            const v = this.hl && c.isMeasure && this.hlRow![i] ? this.hl[ci - this.nCat][i] : c.values[i];
            td.textContent = fmt(v, cellFormat(c, i));
            // Data category Web URL is a link (only http and https, which launchUrl accepts; javascript: and other text is shown as plain text); on click onBodyClick calls host.launchUrl.
            if (c.url && typeof v === "string" && /^https?:\/\//i.test(v)) { const a = el("span", "lnk", td.textContent); a.setAttribute("role", "link"); a.dataset.u = v; a.title = v; td.replaceChildren(a); }
            // High contrast mode does not paint cells (system colors are used), so conditional information used to vanish entirely; a thick border is used instead of color. Constant per-column colors do not count (they do not distinguish rows).
            if (this.root.classList.contains("hc")) { const f = c.isMeasure ? this.cf[ci - this.nCat] : undefined, rr = this.cfR[ci]; if (f?.fg[i] || f?.bg[i] || rr?.fg[i] || rr?.bg[i]) td.classList.add("cfhit"); }
            if (!this.root.classList.contains("hc")) {
                // Colors from the host first (categorical fx, constant per-column colors), then the color rules the visual evaluates itself (all columns, not only numeric).
                const f = c.isMeasure ? this.cf[ci - this.nCat] : undefined, rr = this.cfR[ci], kc = this.cfConst.get(this.colKeys[ci]), fgc = f?.fg[i] || rr?.fg[i] || kc?.cfc || "", bgc = f?.bg[i] || rr?.bg[i] || kc?.cb || "";   // Per-row color from the host, color rule, constant per-column color.
                // Readable on any theme: a painted cell gets black or white text, whichever reads on the fill; a text color too faint on the theme background is lifted toward the theme text.
                const bgp = bgc ? themeFill(bgc, this.bgHex) : "";   // palette fills turn into dark tints on a dark theme
                const fgr = fgc ? ensureContrast(fgc, bgp && !this.cfIcon ? bgp : this.bgHex, this.fgHex) : bgp && !this.cfIcon ? readableOn(bgp) : "";
                if (fgr && !fgc) td.style.color = fgr;
                if (fgc) { td.style.color = fgr || fgc; const lk = td.firstElementChild as HTMLElement | null; if (lk && lk.classList.contains("lnk")) lk.style.color = "inherit"; }   // A conditional text color wins over the link color.
                // cfIcon switch: the conditional background color is shown as a dot before the number instead of painting the whole cell.
                if (bgc) { if (this.cfIcon) { const d = el("span", "dot"); d.style.background = bgp; td.prepend(d); } else td.style.background = bgp; }
                // A data bar does not paint over a conditional background (a cell color the user set is respected); data bars exist only on numeric columns.
                const rg = c.isMeasure && this.bars && !(bgc && !this.cfIcon) ? this.barRng[ci] : null, b = rg ? barOf(v, rg) : null;
                if (b) { const k = b.neg ? this.bars!.neg : this.bars!.pos; td.classList.add("db"); td.style.backgroundImage = `linear-gradient(90deg, transparent ${b.from}%, ${k} ${b.from}%, ${k} ${b.to}%, transparent ${b.to}%)`; }
            }
            tr.appendChild(td);
        }
        return tr;
    }

    /** Click on a row, group header or collapse arrow (one delegated handler on tbody); a click on the pad passes up to the root, which clears the selection as before. */
    private onBodyClick(e: MouseEvent) {
        const lk = (e.target as HTMLElement).closest(".lnk") as HTMLElement | null;
        if (lk && lk.dataset.u) { e.stopPropagation(); e.preventDefault(); this.host.launchUrl(lk.dataset.u); return; }   // A link click does not select the row.
        const tr = (e.target as HTMLElement).closest("tr"); if (!tr) return;
        const multi = e.ctrlKey || e.metaKey || e.shiftKey;
        if (tr.classList.contains("grp")) {
            const it = this.items[Number(tr.dataset.g)]; if (!it || !it.g) return;
            e.stopPropagation();
            if ((e.target as HTMLElement).closest(".car")) { if (this.collapsed.has(it.path)) this.collapsed.delete(it.path); else this.collapsed.add(it.path); this.refresh(); return; }
            this.pick(it.rows, multi);
        } else if (tr.classList.contains("r")) { e.stopPropagation(); this.pick([Number(tr.dataset.i)], multi); }
    }

    /** Right-click: numeric cells send an id that includes the measure (so the host can offer Show data point as a table); other cells send the row id. A multi-row group header sends an empty id (showContextMenu accepts a single id, and sending the first row would silently filter to that row only). */
    private onBodyCtx(e: MouseEvent) {
        const tr = (e.target as HTMLElement).closest("tr"); if (!tr) return;
        this.dlog(`X ctx ${tr.className.slice(0, 12)}`);
        if (tr.classList.contains("grp")) {
            const it = this.items[Number(tr.dataset.g)]; if (!it || !it.g) return;
            e.preventDefault(); e.stopPropagation();
            this.sel.showContextMenu((it.rows.length === 1 ? this.idAt(it.rows[0]) : {}) as ISelectionId, { x: e.clientX, y: e.clientY });
        } else if (tr.classList.contains("r")) {
            e.preventDefault(); e.stopPropagation();
            const i = Number(tr.dataset.i), td = (e.target as HTMLElement).closest("td"), ci = !td ? -1 : td.dataset.ci ? Number(td.dataset.ci) : Array.prototype.indexOf.call(tr.children, td);
            let id = this.idAt(i);
            if (ci >= this.nCat && this.cols[ci]?.isMeasure) id = this.idBuilder(i).withMeasure(this.colKeys[ci]).createSelectionId();
            this.sel.showContextMenu(id, { x: e.clientX, y: e.clientY });
        }
    }

    /** Landing page shown while no field is bound (supportsLandingPage). */
    private landing(): HTMLElement {
        const d = el("div", "empty land");
        d.append(el("div", "lt", "Master Table"), el("div", "", T("Msg_land1", "1. Drag columns into Rows (as many as you like)")),
            el("div", "", T("Msg_land2", "2. Drag measures or number columns into Values")),
            el("div", "", T("Msg_land3", "3. Click a column header to sort, use ▾ to filter, group or freeze columns")));
        return d;
    }

    /** Power BI tooltip on hovering a row: every column value of the row plus the row id (works with report page tooltips); a group header shows the group name, row count and group total. */
    private showTip(r: number, ev: MouseEvent) {
        const ts = this.host.tooltipService; if (!ts || !ts.enabled()) return;
        const it = this.items[r]; if (!it) return;
        try {
            let items: powerbi.extensibility.VisualTooltipDataItem[], ids: ISelectionId[];
            if (it.g) {
                items = [{ displayName: this.cols[this.groups[it.level]].name, value: it.label }, { displayName: T("Msg_tipRows", "Rows"), value: n0(it.count) }];
                let k = 0; this.cols.forEach(c => { if (!c.isMeasure) return; const s = it.sums[k++]; if (s !== null) items.push({ displayName: c.name, value: fmt(s, totalFormat(c)) }); });
                ids = it.rows.slice(0, 1000).map(x => this.idAt(x));
            } else {
                const i = (it as { g: false; i: number }).i;
                items = this.cols.map(c => ({ displayName: c.name, value: fmt(c.values[i], cellFormat(c, i)) }));
                ids = [this.idAt(i)];
            }
            ts.show({ coordinates: [ev.clientX, ev.clientY], isTouchEvent: false, dataItems: items, identities: ids });
        } catch (e) { /* A tooltip failure must not break the table. */ }
    }
    private hideTip() { try { this.host.tooltipService?.hide({ immediately: true, isTouchEvent: false }); } catch (e) { /* ignore */ } }

    /** Assign a position id to the drawn rows, then mark the focused row and set aria-activedescendant for screen readers. */
    private paintKey() {
        if (!this.tbody) return;
        const rows = this.tbody.querySelectorAll<HTMLTableRowElement>("tr.r, tr.grp");
        let r = this.win[0], on: HTMLTableRowElement | null = null;
        rows.forEach(tr => {
            const id = "mt-r" + r, ai = String(r + 2), sl = tr.classList.contains("sel") ? "true" : "false";   // Write only what differs so rows that stay are not touched on every scroll step.
            if (tr.id !== id) tr.id = id; if (tr.getAttribute("role") !== "row") tr.setAttribute("role", "row");
            if (tr.getAttribute("aria-rowindex") !== ai) tr.setAttribute("aria-rowindex", ai); if (tr.getAttribute("aria-selected") !== sl) tr.setAttribute("aria-selected", sl);
            const k = r === this.kr; tr.classList.toggle("kf", k); if (k) on = tr; else if (tr.hasAttribute("aria-label")) tr.removeAttribute("aria-label"); r++;
        });
        this.wrap.setAttribute("aria-rowcount", String(this.items.length + 1));
        if (on) {
            // Narrator on Desktop read a row moved to with the arrow keys as just "row": the row aria-activedescendant points to needs its own name.
            const o = on as HTMLTableRowElement, lab = this.rowName(this.kr, o); if (o.getAttribute("aria-label") !== lab) o.setAttribute("aria-label", lab);
            this.wrap.setAttribute("aria-activedescendant", o.id);
        } else this.wrap.removeAttribute("aria-activedescendant");
    }

    /** Accessible name of item r: "Header value, Header value, ..." over the columns on screen, or the group header text. */
    private rowName(r: number, tr: HTMLTableRowElement): string {
        const it = this.items[r];
        if (!it) return (tr.textContent || "").trim();
        if (it.g) {   // same parts as the group tooltip: "Region: East, Rows 120, Amount 1,234.00"
            const g = [this.cols[this.groups[it.level]].name + ": " + it.label, T("Msg_tipRows", "Rows") + " " + n0(it.count)];
            let k = 0; this.cols.forEach(c => { if (!c.isMeasure) return; const s = it.sums[k++]; if (s !== null && s !== undefined) g.push(c.name + " " + fmt(s, totalFormat(c))); });
            return g.join(", ");
        }
        const i = (it as { g: false; i: number }).i, parts: string[] = [];
        for (const d of this.drawnCols()) {
            if (Array.isArray(d)) continue;
            const c = this.cols[d]; if (this.hidden.has(this.colKeys[d]) || this.cfSrc.has(d)) continue;
            const v = this.hl && c.isMeasure && this.hlRow![i] ? this.hl[d - this.nCat][i] : c.values[i];
            parts.push(c.name + " " + fmt(v, cellFormat(c, i)));
        }
        return parts.join(", ");
    }

    /** Scroll so the focused row is on screen (minus the sticky header), then redraw. */
    private showKey() {
        const N = this.items.length; if (!N) { this.kr = -1; return; }
        this.kr = Math.max(0, Math.min(N - 1, this.kr));
        const head = this.table?.tHead?.offsetHeight || this.rh, top = this.kr * this.rh, view = this.wrap.clientHeight - head, k = this.vscale(N).k, v = this.wrap.scrollTop * k;   // positions in full-height pixels (k > 1 when the scroll range is compressed)
        if (top < v) this.wrap.scrollTop = top / k;
        else if (top + this.rh > v + view) this.wrap.scrollTop = (top + this.rh - view) / k;
        this.paintBody(true);
    }

    private onKey(e: KeyboardEvent) {
        const tg = e.target as HTMLElement;
        // The filter button in a column header sits inside the table box, so Tab can land on it (arrow keys would scroll the box instead); Down arrow from the button enters the rows.
        if (tg !== this.wrap) { if (tg.closest(".hb") && e.key === "ArrowDown") { e.preventDefault(); this.wrap.focus({ preventScroll: true }); if (this.kr < 0) this.kr = 0; this.showKey(); } return; }
        const N = this.items.length; if (!N) return;
        const page = Math.max(1, Math.floor((this.wrap.clientHeight - this.rh) / this.rh) - 1), it = this.items[Math.max(0, this.kr)];
        const mv: Record<string, number> = { ArrowDown: 1, ArrowUp: -1, PageDown: page, PageUp: -page };
        if (mv[e.key] !== undefined) { this.kr = (this.kr < 0 ? 0 : this.kr + mv[e.key]); }
        else if (e.key === "Home") this.kr = 0;
        else if (e.key === "End") this.kr = N - 1;
        else if ((e.key === "Enter" || e.key === " ") && it) { this.pick(it.g ? it.rows : [(it as { g: false; i: number }).i], e.ctrlKey || e.metaKey || e.shiftKey); e.preventDefault(); this.paintKey(); return; }
        else if ((e.key === "ArrowLeft" || e.key === "ArrowRight") && it && it.g) {
            const open = !this.collapsed.has(it.path);
            if (e.key === "ArrowLeft" && open) this.collapsed.add(it.path); else if (e.key === "ArrowRight" && !open) this.collapsed.delete(it.path); else return;
            e.preventDefault(); this.refresh(); this.showKey(); return;
        }
        else if ((e.key === "F10" && e.shiftKey) || e.key === "ContextMenu") {
            const tr = this.tbody.querySelector<HTMLTableRowElement>("tr.kf"), b = tr ? tr.getBoundingClientRect() : this.wrap.getBoundingClientRect();
            const id = it && !it.g ? this.idAt((it as { g: false; i: number }).i) : it && it.g && it.rows.length === 1 ? this.idAt(it.rows[0]) : {};
            this.sel.showContextMenu(id as ISelectionId, { x: b.left + 24, y: b.top + b.height / 2 }); e.preventDefault(); return;
        }
        else return;
        e.preventDefault(); this.showKey();
    }

    /** Color rules marked "totals" on a total cell (same look as a body cell: theme-adjusted fill, readable text, a dot when the dot switch is on, a border in high contrast). */
    private paintTotCf(cell: HTMLElement, ci: number, v: number | null) {   // v: total shown in the cell (null = none)
        if (!this.cfRuleList.some(r => r.tot)) return;
        const tc = totalColor(this.cfRuleList, ci, v); if (!tc.bg && !tc.fg) return;
        if (this.root.classList.contains("hc")) { cell.classList.add("cfhit"); return; }
        const bgp = tc.bg ? themeFill(tc.bg, this.bgHex) : "";
        const fgr = tc.fg ? ensureContrast(tc.fg, bgp && !this.cfIcon ? bgp : this.bgHex, this.fgHex) : bgp && !this.cfIcon ? readableOn(bgp) : "";
        if (fgr) cell.style.color = fgr;
        if (bgp) { if (this.cfIcon) { const d = el("span", "dot"); d.style.background = bgp; cell.prepend(d); } else cell.style.background = bgp; }
    }
    /** Group header: the label cell spans all row columns (frozen left) plus the group total under each measure; clicking the arrow collapses or expands, clicking elsewhere selects every row of the group (Ctrl adds) and sends it to filter other visuals. */
    /** Total row at the end of the table (like Microsoft's table): sums only the rows visible after filter and search, using each column's aggregation; measures that cannot be summed show a dash; sticks to the bottom while scrolling. */
    private paintTotal() {
        if (!this.tfoot) return;
        const ms = this.cols.map((c, i) => c.isMeasure ? i : -1).filter(i => i >= 0);
        if (!this.showTotal || !ms.length || !this.nCat) { this.tfoot.replaceChildren(); return; }
        // Data hit the cap: the total covers only the loaded rows, and the label must say so (it used to read as a total of all the data).
        // A measure in the Totals field = whole-data total from the model, used when the table shows every loaded row (no filter local to the visual); columns without one use the sum of the loaded rows as before.
        const part = this.loadSt === "limit" || this.loadSt === "partial", useM = this.modelTot.length > 0 && this.rows.length === this.n;
        const tix = (ci: number) => ci >= this.nCat ? this.modelTotKey.indexOf(this.colKeys[ci]) : -1;   // by key, not position: the user may have dragged value columns into another order
        const mOf = (ci: number) => { const k = tix(ci), v = useM && k >= 0 && k < this.modelTot.length ? this.modelTot[k] : null; return typeof v === "number" ? v : null; };
        const allM = ms.every(ci => mOf(ci) !== null), lpart = part && !allM;
        const L = this.lefts(), tr = el("tr", "tot"), lab = el("td", "tl", lpart ? T("Msg_totalPartial", "Total (incomplete)") : T("Msg_total", "Total"));
        if (lpart) lab.title = T("Msg_totalPartialTip", "Data hit the Power BI limit, this total covers only the loaded rows");
        else if (allM) lab.title = T("Msg_totalModelTip", "Whole-data total from the measure in the Totals well");
        lab.colSpan = Math.min(1000, this.nCat); if (this.fz > 0) { lab.classList.add("fz"); lab.style.left = L[0] + "px"; }
        tr.appendChild(lab); if (this.nCat > 1000) tr.append(...this.spacers("td", 1000, this.nCat));   // a cell spans at most 1,000 columns: the rest of the label area is spacer cells
        const sums = rollUp(this.cols, this.rows, ms);
        ms.forEach((ci, k) => {
            const c = this.cols[ci], cell = el("td", "n"), mv = mOf(ci);
            if (mv !== null) { cell.textContent = fmt(mv, totalFormat(c)); cell.title = T("Msg_totalModelTip", "Whole-data total from the measure in the Totals well") + (this.modelTotSrc[tix(ci)] ? " (" + this.modelTotSrc[tix(ci)] + ")" : "") + (this.vcTot.has(this.modelTotSrc[tix(ci)] || "") ? " " + T("Msg_totalVcTip", "Computed by a visual calculation, which slows queries on large data (Service, 1 million rows: page about 2 to 3 times slower). A measure in the Totals well is faster.") : ""); cell.classList.add("mtot"); }
            else if (sums[k] === null && !c.roll) { cell.textContent = "–"; cell.title = T("Msg_naTotTip", "Cannot total here: {0} of each row does not add up to the whole table", c.agg || c.name); }
            else { cell.textContent = fmt(sums[k], totalFormat(c)); cell.title = cell.textContent; }
            const tv = mv !== null ? mv : sums[k]; this.paintTotCf(cell, ci, typeof tv === "number" ? tv : null);
            tr.appendChild(cell);
        });
        this.tfoot.replaceChildren(tr);
    }

    private groupRow(it: Extract<Item, { g: true }>, L: number[], r: number): HTMLTableRowElement {
        const tr = el("tr", "grp l" + Math.min(it.level, 3)), td = el("td", "gc");
        td.colSpan = Math.min(1000, this.nCat); if (this.fz > 0) { td.classList.add("fz"); td.style.left = L[0] + "px"; }
        const open = !this.collapsed.has(it.path), car = el("span", "car", open ? "▾" : "▸");
        car.setAttribute("role", "button"); car.title = open ? T("Msg_collapse", "Collapse group") : T("Msg_expand", "Expand group");
        td.style.paddingLeft = (6 + it.level * 16) + "px";
        td.append(car, el("span", "gn", this.cols[this.groups[it.level]].name + ": "), el("span", "gv", it.label), el("span", "cnt", " (" + T("Msg_rows", "{0} rows", n0(it.count)) + ")"));
        tr.appendChild(td); if (this.nCat > 1000) tr.append(...this.spacers("td", 1000, this.nCat));
        let k = 0;
        this.cols.forEach((c, ci) => {
            if (!c.isMeasure) return;
            const s = it.sums[k++], cell = el("td", "n");
            if (s === null && !c.roll) { cell.textContent = "–"; cell.title = T("Msg_naTip", "Group total not available: adding up {0} of each row does not give the group value", c.agg || T("Msg_modelMeasure", "the model measure")); cell.classList.add("na"); }
            else { cell.textContent = fmt(s, totalFormat(c)); cell.title = cell.textContent; }
            tr.appendChild(cell); void ci;
        });
        tr.dataset.g = String(r);
        return tr;
    }

    private paintSel() {
        const any = this.selRows.size > 0;
        this.tbody?.querySelectorAll<HTMLTableRowElement>("tr.r").forEach(tr => {
            const i = Number(tr.dataset.i), on = any && this.selRows.has(i);
            tr.classList.toggle("sel", on);
            tr.classList.toggle("dim", (any && !on) || (this.hlRow !== null && !this.hlRow[i]));
        });
        this.tbody?.querySelectorAll<HTMLTableRowElement>("tr.grp").forEach(tr => {
            const it = this.items[Number(tr.dataset.g)];
            tr.classList.toggle("sel", any && !!it && it.g && it.rows.every(r => this.selRows.has(r)));
        });
    }

    private interactive(): boolean {
        const hc = (this.host as { hostCapabilities?: { allowInteractions?: boolean } }).hostCapabilities;
        return !(hc && hc.allowInteractions === false);   // Pinned on a dashboard: selection is not allowed.
    }

    /**
     * Click on a row or group header (sent as a TupleFilter with applyJsonFilter, no longer selectionManager.select):
     * plain click = replace (clicking the same set again clears it); Ctrl/Shift = toggle only the clicked row; the rows painted as selected are the rows the filter really covers (including rows identical in every category column).
     */
    private pick(rows: number[], multi: boolean) {
        if (!this.interactive()) return;
        let next: Set<number>;
        if (multi) {
            next = new Set(this.selRows); const all = rows.every(r => next.has(r));
            for (const r of rows) { if (all) next.delete(r); else next.add(r); }
        } else {
            const same = rows.length === this.selRows.size && rows.every(r => this.selRows.has(r));
            next = same ? new Set() : new Set(rows);
        }
        if (next.size === 0) { this.dropSel(); return; }
        const plan = planSelection(this.cols, this.nCat, this.colKeys, [...next]);
        if (plan.kind === "over") { this.pageNote.textContent = T("Msg_overSel", "More than {0} rows selected, cannot send to the page", n0(plan.cap)); return; }
        if (plan.kind !== "tuple") { this.pageNote.textContent = T("Msg_noTarget", "Cannot send the filter to the page (field has no column name)"); return; }
        this.pageNote.textContent = ""; this.pagePushed = false; this.applyJson(plan.filter);
        this.selRows = new Set(rowsOfTuples(this.cols, this.nCat, this.colKeys, this.sx(), plan.filter.target, plan.filter.values.map(t => t.map(c => c.value))));
        this.paintSel();
    }

    /**
     * Click on empty space or Esc: clears only the row selection; the page-wide filter that comes from column-header filters and search must stay (the filter chip stays).
     * Removing the whole general.filter field used to refill every card on the page while the table was still filtered.
     * No selected row = do not call the host (avoids reloading data); a page-wide filter left with nothing backing it (switch off, or no filter) = remove.
     */
    private clearSel() {
        if (this.selRows.size > 0) { this.dropSel(); return; }
        if (this.pagePushed && !this.pageActive()) this.clearPush();
    }
    private viewActive(): boolean { return this.view.filters.size > 0 || !!this.view.color?.f || this.view.search.trim() !== "" || [...(this.view.cs || new Map<number, string>()).values()].some(t => t.trim() !== ""); }
    private pageActive(): boolean { return this.sendToPage && this.viewActive(); }
    /** Clear the row selection, then restore the page-wide filter (if any) instead of removing the whole field, because row selection and the page-wide filter share the single general.filter field. */
    private dropSel() {
        this.selRows = new Set(); this.paintSel();
        if (this.pageActive()) { this.pushPage(); if (this.pagePushed) return; this.applyJson(null); return; }   // Cannot be sent (over the cap): clear the selected rows from the host and keep the reason text.
        this.pagePushed = false; this.pageNote.textContent = ""; this.applyJson(null);
    }

    /** Send the filter to the host (null = clear with FilterAction.remove) and remember what was sent, to tell an echo or a stale value the host returns late from a change the host made itself. */
    private applyJson(filter: unknown) {
        const canon = filter === null ? "none" : canonOf(Array.isArray(filter) ? filter : [filter]), prev = this.jfCanon;
        this.dlog(`J ${canon.slice(0, 50)}`);
        try { this.host.applyJsonFilter(filter as powerbi.IFilter, "general", "filter", filter === null ? powerbi.FilterAction.remove : powerbi.FilterAction.merge); } catch (e) { return; }
        this.jfCanon = canon; this.jfNB = filter === null ? "none" : canonOf(Array.isArray(filter) ? filter : [filter], true); this.jfDec = filter === null ? null : decodeFilters(Array.isArray(filter) ? filter : [filter]);
        const now = Date.now(); this.sent.set(canon, now); for (const [k, t] of this.sent) if (now - t > 10000) this.sent.delete(k);
        this.awaitC = canon; this.awaitPrev = prev;   // Wait for the host to acknowledge (echo) what was just sent.
        this.sendT = now; this.sentEver.delete(canon); this.sentEver.add(canon); if (this.sentEver.size > 64) this.sentEver.delete(this.sentEver.values().next().value as string);
    }
    private clearPush() { if (this.pagePushed) { this.pagePushed = false; this.applyJson(null); } }

    /**
     * Read the filter state the host holds (options.jsonFilters): a restore from a bookmark or a reopened file makes the filter chips and selected rows match the host.
     * Equal to what we sent, or a value we sent a moment ago (an update the host returns late) = do nothing (no flicker, no view reset); force = the data changed, recompute the selected rows.
     */
    private syncFromHost(o: VisualUpdateOptions, force: boolean) {
        if (!this.cols.length) return;
        const jf = (o as unknown as { jsonFilters?: unknown }).jsonFilters, canon = canonOf(jf);
        if (canon === this.jfCanon) {
            if (canon === this.awaitC) {   // The host acknowledged the latest value sent.
                // Something sent earlier is returned after this = the host really changed it (bookmark), not a stale value: clear the list of sent values.
                // Without this, a bookmark that matched an entry in the sent list within 10 s was silently ignored.
                this.awaitC = ""; this.awaitPrev = "";
                for (const k of [...this.sent.keys()]) if (k !== canon) this.sent.delete(k);
                for (const k of [...this.sentEver]) if (k !== canon) this.sentEver.delete(k);
            }
            if (force && this.selRows.size > 0 && this.jfDec && this.jfDec.kind === "tuple") this.selRows = new Set(rowsOfTuples(this.cols, this.nCat, this.colKeys, this.sx(), this.jfDec.targets, this.jfDec.tuples)), this.paintSel();
            return;
        }
        const t = this.sent.get(canon); if (t !== undefined && Date.now() - t < 10000) return;   // An old update the host returns late (something we sent earlier).
        // Sent less than 5 s ago, and the host returns a shape we sent earlier (more than 10 s ago): this is the state before the host accepted the new value, not a user change.
        // Example: after replacing <=31/12/2023 with 2022, the host returned 2023 within 0.7 s and the box reverted to 2023; clearing the box brought the old value back.
        if (Date.now() - this.sendT < 5000 && this.sentEver.has(canon)) { this.dlog("H stale ignored"); return; }
        // The host has not yet acknowledged what was just sent and returns the state from before the send (cold data on Service): stale.
        // It used to be trusted, which set pagePushed = false; after the box was cleared nothing was sent and the cards stayed filtered.
        if (this.awaitC && canon !== this.awaitC && canon === this.awaitPrev && Date.now() - this.sendT < 30000) { this.dlog("H stale prev ignored"); return; }
        if (canonOf(jf, true) === this.jfNB && canon !== "none") { this.jfCanon = canon; return; }   // Differs from what was sent only by empty values (the host drops nulls): an echo.
        // A row selection (TupleFilter) is matched against the rows: while a new set is still loading, the rows held are the old table, so wait for the complete set
        // (remembering the filter now would make the complete update look unchanged, and the selection would never be drawn).
        if (!force && this.loadSt === "loading") { const d0 = decodeFilters(jf); if (d0 && d0.kind === "tuple") return; }
        this.jfCanon = canon; this.jfNB = canonOf(jf, true);
        const d = decodeFilters(jf); this.jfDec = d; this.dlog(`H ${d ? d.kind : "none"} force=${force ? 1 : 0}`);
        if (!d) {
            if (canon === "none" && (this.pagePushed || this.selRows.size > 0)) { this.pagePushed = false; this.selRows = new Set(); this.paintSel(); }
            return;
        }
        // The filter the host holds equals what the table would send from the current view (e.g. a search converted to a set of values that covers it exactly): it is our own and must not come back as a filter chip.
        if (this.sendToPage && this.viewActive()) {
            const ex = planPageFilter(this.cols, this.nCat, this.colKeys, this.view, this.rows, this.sx(), { complete: this.loadSt === "complete" });
            if ((ex.kind === "basic" || ex.kind === "tuple" || ex.kind === "empty") && canonOf(Array.isArray(ex.filter) ? ex.filter : [ex.filter], true) === canonOf(jf, true)) { this.pagePushed = true; this.selRows = new Set(); this.paintSel(); return; }
        }
        if (d.kind === "basic") {
            const cur0 = this.view.cs || new Map<number, string>(), m = viewFiltersOf(d, this.colKeys, this.nCat, this.cols, this.sx(), this.csOn ? cur0 : undefined); if (!m) return;
            const cs = this.csOn ? colSearchOf(d, this.colKeys, this.nCat, cur0) : new Map<number, string>();
            const same = m.size === this.view.filters.size && [...m].every(([c, set]) => { const cur = this.view.filters.get(c); return !!cur && cur.size === set.size && [...set].every(k => cur.has(k)); })
                && cs.size === [...cur0.values()].filter(t => t.trim() !== "").length && [...cs].every(([c, t]) => (cur0.get(c) || "").trim() === t);
            this.pagePushed = true; this.selRows = new Set();
            if (!same) { this.view.filters = m; this.view.cs = cs; this.reSelf = true; this.build(); this.refresh(); } else this.paintSel();
            return;
        }
        const rows = rowsOfTuples(this.cols, this.nCat, this.colKeys, this.sx(), d.targets, d.tuples);
        const setR = new Set(rows);
        if (this.view.search.trim() !== "" && setR.size === this.rows.length && this.rows.every(r => setR.has(r))) { this.pagePushed = true; this.selRows = new Set(); this.paintSel(); return; }   // A search term that was sent (not a row selection).
        this.pagePushed = false; this.selRows = setR; this.paintSel();
    }

    private closeMenu() { this.menu?.remove(); this.menu = null; }

    /** Views panel: click a name to apply that view, the x button deletes it, naming and saving stores the current state (same name replaces). */
    private openViews(anchor: HTMLElement) {
        this.closeMenu(); const m = el("div", "menu vmenu"); this.menu = m;
        if (!this.views.length) m.appendChild(el("div", "note", T("Msg_viewsEmpty", "No shortcuts yet. Set up the table, type a name and save")));
        for (const it of this.views) {
            const row = el("div", "vr"), go = el("button", "mi", it.n), del = el("button", "vx", "×"); del.title = T("Msg_viewDel", "Delete this shortcut");
            go.addEventListener("click", (e) => { e.stopPropagation(); this.applyView(it); });
            del.addEventListener("click", (e) => { e.stopPropagation(); this.saveViews(dropView(this.views, it.n)); this.openViews(anchor); });
            row.append(go, del); m.appendChild(row);
        }
        const nm = el("input", "ms"); nm.type = "text"; nm.placeholder = T("Msg_viewName", "Shortcut name"); nm.maxLength = 40;
        const sv = el("button", "mb pri", T("Msg_viewSave", "Save current layout"));
        const save = () => { if (!nm.value.trim() || !this.colKeys.length) return;
            if (viewsFull(this.views, nm.value)) { full.textContent = T("Msg_viewsFull", "{0} shortcuts is the limit. Delete one you no longer use first (× next to its name).", n0(VIEWS_MAX)); full.hidden = false; nm.focus(); return; }
            this.saveViews(addView(this.views, nm.value, saveView(this.colKeys, this.view, this.groups, this.freeze, this.userW, this.hidden, this.order))); this.openViews(anchor); };   // with the dragged column order, otherwise applying the shortcut resets it
        sv.addEventListener("click", (e) => { e.stopPropagation(); save(); });
        nm.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter") save(); });
        const full = el("div", "note warn"); full.hidden = true; full.setAttribute("role", "status");
        const f = el("div", "mf"); f.append(nm, sv); m.append(f, full); this.place(m, anchor);
    }
    /** Said once per page open, when the user changes something that must be saved to the report while it is open read-only. */
    private roNote() {
        if (!this.ro || this.roSaid || this.ls) return; this.roSaid = true;   // Remembered in the browser: lsPaint says so instead.
        this.pageNote.textContent = T("Msg_roNote", "Read-only view: column order, color rules and saved views last until you close the page and are not kept. The report owner can open it in edit mode and save so everyone sees them"); this.pageNote.classList.add("warn");
    }
    /** Local storage API v2 (enabled by the admin by default, 100 KB per user per visual type, deleted automatically after 29 days without a change); not allowed or not supported = the original path (roNote). */
    /** The key comes from the field set (sorted names), not instanceId: on Service, writes worked but a reopened page could not read them. Tables that use the same field set share the stored state, but it is discarded when the report's own settings do not match (b rb vb). */
    private lsKey() { return this.lsK; }
    private lsMakeKey(): string { let h = 2166136261; for (const ch of [...this.colKeys].sort().join("\n")) { h ^= ch.charCodeAt(0); h = Math.imul(h, 16777619) >>> 0; } return "mt." + h.toString(36) + "." + this.colKeys.length; }
    private lsStart() {
        const sv = (this.host as unknown as { storageV2Service?: powerbi.extensibility.IVisualLocalStorageV2Service }).storageV2Service;
        if (!sv || typeof sv.status !== "function") return;
        sv.status().then(st => {
            if (st !== 0) { this.dlog(`L status ${st}`); return; }   // 0 = PrivilegeStatus.Allowed
            this.ls = sv; this.dlog(`L ok id=${String((this.host as unknown as { instanceId?: string }).instanceId).slice(0, 40)}`); this.lsTry();
        }, () => undefined);
    }
    private lsRemove() { try { this.ls?.remove(this.lsKey()); } catch (e) { this.dlog(`L remove err ${String(e).slice(0, 80)}`); } }
    private canonJ(j: string): string { const lv = j ? loadView(j, this.colKeys) : null; return lv ? saveView(this.colKeys, lv.view, lv.groups, lv.freeze, lv.widths, lv.hidden, lv.order) : j; }
    private curJ(): string { return saveView(this.colKeys, this.view, this.groups, this.freeze, this.userW, this.hidden, this.order); }
    /** After the first draw (the report's own values are known), use the remembered ones if the report is still the same as when they were saved; if the report changed, discard them. */
    private lsTry() {
        if (!this.cols.length || !this.lastO) return;
        if (!this.firstJ) this.firstJ = this.curJ();
        if (!this.ls) return;
        if (!this.lsAsked) {   // Ask once after the field set is known; nothing remembered = stop asking.
            this.lsAsked = true; this.lsK = this.lsMakeKey(); const k = this.lsK;
            this.ls.get(k).then(d => { try { this.lsRec = JSON.parse(d); } catch { this.lsRec = null; } this.dlog(`L got ${k} ${String(d).length}`); if (!this.lsRec) this.lsDone = true; else this.lsTry(); }, () => { this.dlog(`L none ${k}`); this.lsDone = true; });
            return;
        }
        const r = this.lsRec; if (!r || this.lsDone) return; this.lsDone = true;
        if (!this.ro || !this.ls) return;
        const rs = r.s && this.sendToPage ? withFiltersOf(r.s, this.repState || this.firstJ) : r.s;   // Page-wide filters follow the report, not the browser.
        const okS = r.b === this.repState && !!rs, okR = r.rb === this.repRules && typeof r.r === "string", okV = r.vb === this.repViews && typeof r.v === "string";
        this.dlog(`L try s${+okS} r${+okR} v${+okV}`);
        if (!okS && !okR && !okV) { this.lsRemove(); this.lsRec = null; return; }
        this.lsActive = true;
        if (okR) { this.lsRules = r.r!; this.cfRules = r.r!; this.calcRules(); }
        if (okV) { this.lsViews = r.v!; this.viewsJson = r.v!; this.views = parseViews(r.v!); }
        this.lsPaint();
        if (okS && this.canonJ(rs!) !== this.canonJ(this.repState || this.firstJ)) { this.lsForce = rs!; this.snap = null; this.replay = true; this.render(this.lastO); }
        else { this.paintBody(true); this.paintStatus(); }
    }
    /** Read mode: write what differs from the report into the browser; identical to the report in everything = delete. */
    private lsWrite() {
        if (!this.ro || !this.ls || !this.colKeys.length || !this.lsK) return;
        const rep = this.repState || this.firstJ, base = this.canonJ(rep), cur = this.lastJson && this.sendToPage ? withFiltersOf(this.lastJson, rep) : this.lastJson;
        const s = cur && this.canonJ(cur) !== base ? cur : "";
        const r = this.cfRules !== this.repRules ? this.cfRules : undefined, v = this.viewsJson !== this.repViews ? this.viewsJson : undefined;
        if (!s && r === undefined && v === undefined) { if (this.lsActive || this.lsRec) { this.lsRemove(); this.lsRec = null; } this.lsActive = false; this.lsPaint(); return; }
        const rec = { b: this.repState, s, rb: this.repRules, r, vb: this.repViews, v }, d = JSON.stringify(rec);
        if (d.length > 60000) { this.dlog(`L big ${d.length}`); return; }   // 100 KB cap shared by all of the user's tables.
        this.lsRec = rec; this.lsActive = true; this.ls.set(this.lsKey(), d).then(() => this.dlog(`L set ${d.length}`), e => this.dlog(`L setfail ${String(e).slice(0, 60)}`)); this.lsPaint();
    }
    private lsPaint() {
        this.lsBtn.style.display = this.lsActive ? "" : "none";
        const t = T("Msg_lsNote", "Your changes to this table are remembered in your browser only (the report is unchanged, others don't see them)");
        if (this.lsActive) { this.pageNote.textContent = t; this.pageNote.classList.remove("warn"); }
        else if (this.pageNote.textContent === t) { this.pageNote.textContent = ""; this.pageNote.classList.add("warn"); }
    }
    /** Return to the report's own settings: delete what was remembered, then restore the report's state, color rules and views. */
    private lsReset() {
        this.dlog(`L reset rep=${this.repState.length} first=${this.firstJ.length} cur=${this.lastJson.length}`);
        try { this.lsReset2(); } catch (e) { this.dlog(`L reset err ${String(e).slice(0, 120)}`); }
    }
    private lsReset2() {
        this.lsRemove();
        this.lsRec = null; this.lsActive = false; this.lsRules = null; this.lsViews = null; this.lsPaint(); this.closeMenu();
        this.cfRules = this.repRules; this.calcRules();
        this.viewsJson = this.repViews; this.views = parseViews(this.repViews);
        const j = this.repState || this.firstJ;
        this.host.persistProperties({ merge: [{ objectName: "mtState", selector: null, properties: { json: j } }, { objectName: "cf", selector: null, properties: { rules: this.repRules } }, { objectName: "mtViews", selector: null, properties: { json: this.repViews } }] });
        if (this.lastO) { this.lsForce = j; this.lastJson = ""; this.snap = null; this.replay = true; this.render(this.lastO); }
        this.paintBody(true); this.paintStatus();
    }
    private saveViews(list: SavedViewItem[]) {
        this.roNote();
        this.views = list; this.viewsJson = JSON.stringify(list); this.viewsSent = [...this.viewsSent.filter(x => x !== this.viewsJson), this.viewsJson].slice(-50);
        if (this.ls && this.ro) this.lsViews = this.viewsJson;
        this.host.persistProperties({ merge: [{ objectName: "mtViews", selector: null, properties: { json: this.viewsJson } }] }); this.lsWrite();
    }
    private applyView(it: SavedViewItem) {
        const lv = loadView(it.j, this.colKeys); if (!lv) return;
        this.view = lv.view; this.groups = lv.groups; this.freeze = lv.freeze; this.userW = lv.widths; this.hidden = lv.hidden;
        this.q.value = lv.view.search; this.collapsed.clear(); this.wCols = null; this.closeMenu();
        if (lv.order.join("|") !== this.order.join("|") && this.lastO) { this.order = lv.order; this.snap = null; this.replay = true; this.render(this.lastO); this.persist(); this.pushPage(); return; }
        this.relayout(); this.refresh(); this.pushPage();
    }

    /** Excel-style column header menu: sort, freeze up to this column, search in list, select all visible, tick list (with row counts), Invert, paste a list, clear, cancel/OK. */
    /** Custom order panel: the column's values (up to 200) with move up and move down buttons; OK sorts the column in that order, added as the next sort level when other columns are already sorted. */
    private openOrder(ci: number, th: HTMLElement) {
        this.closeMenu(); const m = el("div", "menu corder"); this.menu = m;
        const all = this.sx().distinctOf(ci, null), cap = 200, cur = this.view.orders?.get(ci) || [];
        const byKey = new Map(all.map(d => [d.key, d] as [string, Distinct]));
        let keys = cur.filter(k => byKey.has(k));
        const rest = all.filter(d => !keys.includes(d.key) && d.key !== vkey(null)).sort((a, b) => cmp(a.raw, b.raw)).map(d => d.key);
        keys = [...keys, ...rest].slice(0, cap);
        const btn = (t: string, f: () => void, cls = "mi") => { const b = el("button", cls, t); b.addEventListener("click", (e) => { e.stopPropagation(); f(); }); return b; };
        m.append(el("div", "note", T("Msg_coHint", "Put the values in the order you want, then press OK")));
        const list = el("div", "ml col");
        const draw = (focus = -1, dirBtn = "") => {
            list.replaceChildren(...keys.map((k, i) => {
                const row = el("div", "cor"), lab = el("span", "v", byKey.get(k)?.label ?? k);
                const up = btn("▲", () => { if (i > 0) { [keys[i - 1], keys[i]] = [keys[i], keys[i - 1]]; draw(i - 1, "up"); } }, "mb cup"), dn = btn("▼", () => { if (i < keys.length - 1) { [keys[i + 1], keys[i]] = [keys[i], keys[i + 1]]; draw(i + 1, "dn"); } }, "mb cdn");
                up.title = T("Msg_coUp", "Move up"); dn.title = T("Msg_coDown", "Move down"); up.disabled = i === 0; dn.disabled = i === keys.length - 1;
                up.setAttribute("aria-label", up.title + " " + lab.textContent); dn.setAttribute("aria-label", dn.title + " " + lab.textContent);
                row.append(el("span", "cn", String(i + 1)), lab, up, dn); return row;
            }));
            if (focus >= 0) { const b = list.children[focus]?.querySelector(dirBtn === "up" ? ".cup" : ".cdn") as HTMLButtonElement | null; (b && !b.disabled ? b : list.children[focus]?.querySelector("button:not([disabled])") as HTMLButtonElement | null)?.focus(); }
        };
        draw(); m.append(list);
        if (all.length > cap) m.append(el("div", "note", T("Msg_coCap", "Only the first {0} values are listed; the rest sort after them", String(cap))));
        const apply = () => {
            if (!this.view.orders) this.view.orders = new Map();
            this.view.orders.set(ci, keys.slice());
            if (!this.view.sorts.some(x => x.col === ci)) this.view.sorts = [...this.view.sorts, { col: ci, dir: 1 }];
            this.closeMenu(); this.build(); this.refresh(); this.persist();
        };
        const clear = () => { this.view.orders?.delete(ci); this.closeMenu(); this.build(); this.refresh(); this.persist(); };
        const foot = el("div", "mf");
        if (cur.length) foot.append(btn(T("Msg_coClear", "Back to A to Z"), clear, "mb"));
        foot.append(btn(T("Msg_cancel", "Cancel"), () => this.closeMenu(), "mb"), btn(T("Msg_ok", "OK"), apply, "mb pri"));
        m.append(foot); this.place(m, th);
    }
    private openMenu(ci: number, th: HTMLElement) {
        this.closeMenu(); const c = this.cols[ci], m = el("div", "menu"); this.menu = m;
        const others = new Map(this.view.filters); others.delete(ci);
        // Distinct values are prepared per data set: with no other column filter and no search, the remembered result is used; the whole list is not sorted (only the first 500 in sort order are shown, fetched with topSorted).
        const ocs = new Map(this.view.cs || []); ocs.delete(ci);   // Search boxes of other columns also limit the list (this column's own box does not).
        const ds: Distinct[] = this.sx().distinctOf(ci, others.size === 0 && ocs.size === 0 && foldText(this.view.search, true) === "" ? null : visibleRows(this.cols, this.n, { filters: others, search: this.view.search, sorts: [], cs: ocs }, this.sx()));
        // Incomplete data or the model is filtering (bigMode): the list holds only the loaded values, so it remembers the mode like Power BI's slicer:
        // inv = start from select all (no filter, or an exclude-type filter); unticking a value excludes it, and values not yet loaded stay included. Not inv = include only the ticked values.
        const cur = this.view.filters.get(ci), bigM = this.bigMode(); let inv = !cur || cur.has(NOT_KEY);
        const pick = new Set<string>(!cur ? ds.map(d => d.key) : cur.has(NOT_KEY) ? ds.map(d => d.key).filter(k => !cur.has(k)) : [...cur]);
        const btn = (t: string, f: () => void, cls = "mi") => { const b = el("button", cls, t); b.addEventListener("click", (e) => { e.stopPropagation(); f(); }); return b; };
        m.append(btn(T("Msg_sortAsc", "Sort ascending (A→Z)"), () => { this.view.sorts = [{ col: ci, dir: 1 }]; this.closeMenu(); this.sortChanged(); }),
            btn(T("Msg_sortDesc", "Sort descending (Z→A)"), () => { this.view.sorts = [{ col: ci, dir: -1 }]; this.closeMenu(); this.sortChanged(); }));
        const csOwn = (this.view.cs?.get(ci) || "").trim() !== "", colorOwn = this.view.color?.f?.k === this.colKeys[ci];
        if (cur || csOwn || colorOwn) m.append(btn(T("Msg_clearColFilter", "Clear filter from {0}", c.name), () => {
            this.view.filters.delete(ci); this.view.cs?.delete(ci); if (colorOwn) this.setColor("f", null);
            this.closeMenu(); this.build(); this.refresh(); this.pushPage(); if (this.bigMode()) this.pushSelf(); }));
        if (!c.isMeasure) m.append(btn(T("Msg_customOrder", "Custom order…"), () => this.openOrder(ci, th)));   // Sort in an order the author picks (Open, Waiting, Closed) instead of A to Z.
        m.append(...this.colorMenu(ci, btn));   // Sort and filter by color.
        if (this.colKeys.filter(k => !this.hidden.has(k)).length > 1) m.append(btn(T("Msg_hideCol", "Hide this column"), () => { this.hidden.add(this.colKeys[ci]); this.closeMenu(); this.relayout(); this.refresh(); }));
        if (!c.isMeasure) m.append(btn(this.freeze === ci + 1 ? T("Msg_unfreeze", "Unfreeze columns") : T("Msg_freeze", "Freeze up to this column"), () => { this.freeze = this.freeze === ci + 1 ? 0 : ci + 1; this.closeMenu(); this.build(); this.refresh(); }),
            btn(this.groups.includes(ci) ? T("Msg_ungroup", "Stop grouping by this column") : T("Msg_group", "Group by this column"), () => { const add = !this.groups.includes(ci); this.groups = add ? [...this.groups, ci] : this.groups.filter(x => x !== ci); this.collapsed.clear(); this.closeMenu(); this.refresh(); if (add) this.loadMore(true); }));
        m.append(btn(T("Msg_cfOpen", "Conditional colors…"), () => this.openCf(ci, th)));   // Click-based helper for setting color rules.
        if (c.isMeasure) { m.append(el("div", "note", T("Msg_measNote", "Value column: you can sort. Checkbox filters work on row columns"))); this.place(m, th); return; }
        const qs = el("input", "ms"); qs.type = "search"; qs.placeholder = T("Msg_searchList2", "Search list (separate several values with ,)");
        // Pasting several lines into a one-line box would join them: turn line breaks into commas so the box becomes a value list.
        qs.addEventListener("paste", (e) => { const tx = e.clipboardData?.getData("text") || ""; if (!/[\n\t]/.test(tx)) return; e.preventDefault();
            const a = qs.selectionStart ?? qs.value.length, b = qs.selectionEnd ?? a; qs.value = qs.value.slice(0, a) + parseList(tx).join(", ") + qs.value.slice(b); qs.dispatchEvent(new Event("input", { bubbles: true })); });
        // Incomplete data: the value list and counts come from the loaded rows, but the ticked values are sent to the model to filter all the data (selfFilter).
        // Incomplete data (cap reached): counts are minimums, shown with + and the number of rows they were counted from.
        const part = this.loadSt === "limit" || this.loadSt === "partial";   // counts from loaded rows: said once in the note above the list, no "+" on every row (owner: the mark repeated the note)
        if (part && this.lazySet) m.append(btn(T("Msg_menuLoadAll", "Load all rows so the list is complete"), () => { this.closeMenu(); this.loadMore(true); }));
        const big = bigM ? el("div", "note", T("Msg_bigMenu", "Values listed come from the loaded rows. Ticked values filter the whole model.") + (part ? " " + T("Msg_menuLoaded", "Counts are from the {0} loaded rows.", n0(this.n)) : "")) : null;
        const list = el("div", "ml"); const info = el("div", "note");
        const pinfo = el("div", "note");
        let multi = false;
        // A value that itself holds a comma (Bangkok, Thailand) must still be searchable: when no listed piece matches but the whole text does, it stays a plain search.
        const listOf = (v: string) => {
            if (!/[;,\n\t]/.test(v)) return null;
            const r = matchList(parseList(v), ds); if (r.keys.size) return r;
            const whole = foldText(v, true); return ds.some(d => (d.fl ?? (d.fl = foldText(d.label, true))).includes(whole)) ? null : r;
        };
        // One search box like Excel: one word = values containing it; several values separated by , ; or new lines = exactly those values (they get ticked).
        const draw = () => {
            const ml = listOf(qs.value); multi = !!ml;
            const t = multi ? "" : foldText(qs.value, true); const shown = ml ? ds.filter(d => ml.keys.has(d.key)) : t ? ds.filter(d => (d.fl ?? (d.fl = foldText(d.label, true))).includes(t)) : ds, top = menuTop(shown, 500, this.sx().colIx(ci).simple, this.sx().colIx(ci).nanOdd ? null : this.sx().ranksIfReady(ci)?.ru);
            list.replaceChildren();
            const all = el("label", "mo all"); const ab = el("input"); ab.type = "checkbox"; ab.checked = shown.every(d => pick.has(d.key));
            ab.addEventListener("change", () => { if (!t && !multi) inv = ab.checked; shown.forEach(d => ab.checked ? pick.add(d.key) : pick.delete(d.key)); draw(); });
            // Swap ticks sits on the same line as Select all: both act on the whole list.
            const sw = el("button", "swp", T("Msg_swapTicks", "Invert selection")); sw.type = "button"; sw.title = T("Msg_swapTicksTip", "Select the values not selected and clear the ones selected");
            sw.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); inv = !inv; const s2 = new Set(ds.map(d => d.key).filter(k => !pick.has(k))); pick.clear(); s2.forEach(k => pick.add(k)); draw(); });
            all.append(ab, el("span", "", t || multi ? T("Msg_selVisible", "Select all shown") : T("Msg_selAll", "Select all")), ...(t || multi ? [] : [sw])); list.appendChild(all);
            for (const d of top) {
                const lb = el("label", "mo"); const b = el("input"); b.type = "checkbox"; b.checked = pick.has(d.key);
                b.addEventListener("change", () => { b.checked ? pick.add(d.key) : pick.delete(d.key); info.textContent = T("Msg_picked", "{0} of {1} values selected", n0(pick.size), n0(ds.length)); });
                lb.append(b, el("span", "v", d.label), el("span", "cnt", n0(d.count))); list.appendChild(lb);
            }
            info.textContent = T("Msg_picked", "{0} of {1} values selected", n0(pick.size), n0(ds.length)) + (shown.length > 500 ? " " + T("Msg_first500", "(showing first 500, search to find more)") : "");
        };
        qs.addEventListener("input", () => {
            const r = listOf(qs.value);
            if (r) {
                const ex = extraOf(r.missing); inv = false; pick.clear(); r.keys.forEach(k => pick.add(k)); ex.forEach(k => pick.add(k));
                pinfo.textContent = ex.length ? T("Msg_foundBig", "{0} found in the loaded rows, {1} more will be looked up in the whole model", n0(r.keys.size), n0(ex.length)) : T("Msg_found", "{0} found, {1} not found", n0(r.keys.size), n0(r.missing.length)) + (r.missing.length ? ` (${r.missing.slice(0, 3).join(", ")})` : "");
            } else pinfo.textContent = "";
            draw();
        });
        // Incomplete data: a listed value not found in the loaded rows is stored as a key() key (strings as string:, numbers as number:) so the model can look it up in all the data through selfFilter; date columns are not supported.
        const kind = colKindOf(c), extraOf = (miss: string[]) => !big ? [] : kind === "text" ? miss.map(x => "string:" + x) : kind === "num" ? miss.map(x => x.replace(/[,\s]/g, "")).filter(x => /^-?\d+(\.\d+)?$/.test(x)).map(x => "number:" + Number(x)) : [];
        const foot = el("div", "mf");
        foot.append(btn(T("Msg_cancel", "Cancel"), () => this.closeMenu(), "mb"), btn(T("Msg_ok", "OK"), () => {
            // Everything the menu shows ticked = no filter (compared as sets, not counts: values ticked outside the list because a search hid them must not make the filter vanish silently).
            if (bigM && inv) {
                // Excluded = values unticked in the list plus values previously excluded that are not in the list now; none = no filter.
                const dk = new Set(ds.map(d => d.key)), ex = ds.map(d => d.key).filter(k => !pick.has(k));
                if (cur && cur.has(NOT_KEY)) for (const k of cur) if (k !== NOT_KEY && !dk.has(k)) ex.push(k);
                if (ex.length) this.view.filters.set(ci, new Set([NOT_KEY, ...ex])); else this.view.filters.delete(ci);
            }
            else if (!bigM && pick.size === ds.length && ds.every(d => pick.has(d.key))) this.view.filters.delete(ci);
            else this.view.filters.set(ci, new Set(pick));
            this.closeMenu(); this.build(); this.refresh(); this.pushPage();
        }, "mb pri"));
        m.append(qs, pinfo, ...(big ? [big] : []), list, info, foot); draw(); this.place(m, th);
    }

    /** Click-based color rule helper: writes the rule into the Format > Color rules field, as the same text one would type.
     *  Enter a condition like the box under the column header (empty = whole column), then click a color to add a rule; rules can be removed one by one. */
    private openCf(ci: number, th: HTMLElement) {
        this.closeMenu(); const c = this.cols[ci], m = el("div", "menu cfm"); this.menu = m;
        const btn = (t: string, f: () => void, cls = "mi") => { const b = el("button", cls, t); b.addEventListener("click", (e) => { e.stopPropagation(); f(); }); return b; };
        m.append(el("div", "mh", T("Msg_cfTitle", "Conditional colors: {0}", c.name)));
        const list = el("div", "cfl"), note = el("div", "note");
        const draw = () => {
            list.replaceChildren();
            const rs = rulesOfCol(this.cfRules, c.name);
            if (!rs.length) list.append(el("div", "note", T("Msg_cfNone", "No color rules for this column yet")));
            for (const r of rs) {
                const row = el("div", "cfr"), sw = el("span", "sw"), fc = r.src ? this.srcColors(r.src) : [];
                sw.style.background = fc.length > 1 ? "linear-gradient(90deg, " + fc.join(", ") + ")" : fc.length ? fc[0] : r.scale && r.scale.every(Boolean) ? "linear-gradient(90deg, " + r.scale.join(", ") + ")" : r.color || "transparent";
                const x = btn("✕", () => { this.setRules(removeRule(this.cfRules, r.i)); draw(); }, "cfx"); x.title = T("Msg_cfDel", "Remove this rule");
                row.append(sw, el("span", "cft", r.text), x); list.append(row);
            }
        };
        const q = el("input", "cfq"); q.type = "text"; q.placeholder = T("Msg_cfCondPh", "Condition, e.g. >=100 (empty = whole column)");
        const fl = el("label", "cff"), fb = el("input"); fb.type = "checkbox"; fl.append(fb, el("span", "", T("Msg_cfFont", "Color the text (unticked = background)")));
        const tl = el("label", "cff"), tb = el("input"); tb.type = "checkbox"; tl.append(tb, el("span", "", T("Msg_cfTotals", "Also color the total row")));   // like Apply to: Values and totals
        const sws = el("div", "cfs");
        const add = (color: string) => {   // one click adds a rule with this color for the condition typed above
            const t = ruleText(c.name, q.value, color, fb.checked, tb.checked), chk = t ? parseColorRules(t, this.cols) : null;
            if (!t || !chk || chk.bad.length || !chk.rules.length) { note.textContent = T("Msg_cfBadCond", "Condition not understood, use the same format as the boxes under the headers"); return; }
            this.setRules(addRule(this.cfRules, t)); q.value = ""; note.textContent = ""; draw(); paint();
        };
        const sw = (color: string, nm: string, look = color) => { const b = btn("", () => add(color), "sw swb"); b.style.background = look; b.title = nm; b.setAttribute("aria-label", nm); return b; };
        // Swatches follow the mode: soft fills for backgrounds, deep tones for text; colors already used in the rules (any column) come after them so a house color is one click away.
        const custom = el("div", "cfc"), pick = el("input", "cfp") as HTMLInputElement, hexIn = el("input", "cfh") as HTMLInputElement;
        pick.type = "color"; pick.value = "#118DFF"; pick.setAttribute("aria-label", T("Msg_cfOther", "Other color…"));
        hexIn.type = "text"; hexIn.maxLength = 7; hexIn.placeholder = "#RRGGBB"; hexIn.value = pick.value.toUpperCase(); hexIn.setAttribute("aria-label", T("Msg_cfHex", "Color code"));
        pick.addEventListener("input", () => { hexIn.value = pick.value.toUpperCase(); });
        hexIn.addEventListener("input", () => { if (/^#[0-9A-Fa-f]{6}$/.test(hexIn.value)) pick.value = hexIn.value.toLowerCase(); });
        hexIn.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter") useCustom(); });
        const useCustom = () => { const v = hexIn.value.trim(); if (!/^#[0-9A-Fa-f]{6}$/.test(v)) { note.textContent = T("Msg_cfHexBad", "Type a color code like #C4314B"); return; } add(v.toUpperCase()); };
        custom.append(pick, hexIn, btn(T("Msg_cfUse", "Use"), useCustom, "mb"));
        const other = btn(T("Msg_cfOther", "Other color…"), () => { custom.hidden = !custom.hidden; if (!custom.hidden) hexIn.focus(); }, "mb cfo"); custom.hidden = true;
        const paint = () => {
            const fg = fb.checked, base = SWATCHES.map(w => fg ? w.fg : w.bg), used: string[] = [], shown = (c0: string) => fg ? ensureContrast(c0, this.bgHex, this.fgHex) : themeFill(c0, this.bgHex);   // swatches look the way the cells will
            for (const r of parseColorRules(this.cfRules, this.cols).rules) { const u = String(r.color || "").toUpperCase(); if (/^#[0-9A-F]{6}$/.test(u) && !base.includes(u) && !used.includes(u) && used.length < 6) used.push(u); }
            sws.replaceChildren(...SWATCHES.map(w => { const c0 = fg ? w.fg : w.bg; return sw(c0, T("Msg_sw" + w.name, w.name), shown(c0)); }), ...used.map(u => sw(u, u)), other);
        };
        fb.addEventListener("change", paint); paint();
        // Color scale by value (like the fx gradient and Excel's color scales): numeric columns only; one click adds "<column>: scale <low> [<middle>] <high>".
        const scl = el("div", "cfs cfsc");
        if (colKindOf(c) === "num") {
            scl.append(el("span", "cfl2", T("Msg_cfScale", "Color scale by value")));
            for (const [nm, def, cs] of [["Msg_cfScaleGreen", "White to green", ["#FFFFFF", "#63BE7B"]], ["Msg_cfScaleBlue", "White to blue", ["#FFFFFF", "#5A8AC6"]], ["Msg_cfScaleRyg", "Red, yellow, green", ["#F8696B", "#FFEB84", "#63BE7B"]]] as Array<[string, string, string[]]>) {
                const lab = T(nm, def), b = btn("", () => { this.setRules(addRule(this.cfRules, c.name + ": scale " + cs.join(" "))); note.textContent = ""; draw(); paint(); }, "sw swb scb");
                b.style.background = "linear-gradient(90deg, " + cs.join(", ") + ")"; b.title = lab; b.setAttribute("aria-label", lab); scl.appendChild(b);
            }
        }
        // Color from a field (like the fx Field value style): columns whose values are all colors, e.g. a measure returning "#D64550"; one click adds "<column>: [text] from <color column>" and the color column stops showing as a column.
        const fromBox = el("div", "cfs cfsc");
        const srcs = this.cols.map((x, k) => ({ x, k })).filter(o => o.k !== ci && looksLikeColors(o.x.values));
        if (srcs.length) {
            fromBox.append(el("span", "cfl2", T("Msg_cfFrom", "Color from a field")));
            for (const o of srcs) fromBox.appendChild(btn(o.x.name, () => {
                const t = ruleText(c.name, "", "", fb.checked, false, o.x.name);
                if (!t) { note.textContent = T("Msg_cfBadCond", "Condition not understood, use the same format as the boxes under the headers"); return; }
                this.setRules(addRule(this.cfRules, t)); note.textContent = ""; draw(); paint();
            }, "mb"));
        }
        m.append(list, q, fl, ...(c.isMeasure ? [tl] : []), sws, custom, ...(scl.childNodes.length ? [scl] : []), ...(fromBox.childNodes.length ? [fromBox] : []), note, el("div", "note", T("Msg_cfWhere", "Rules are kept in Format > Conditional formatting > Color rules")));
        const foot = el("div", "mf"); foot.append(btn(T("Msg_back", "Back"), () => this.openMenu(ci, th), "mb"), btn(T("Msg_close", "Close"), () => this.closeMenu(), "mb")); m.append(foot);
        draw(); this.place(m, th); q.focus();
    }
    /** Recompute the rules after cfRules changed and repaint; a change in the columns used as color sources ("from" rules) hides or shows them, so the layout is rebuilt. */
    private rulesChanged() {
        const src0 = [...this.cfSrc].join(); this.calcRules();
        if ([...this.cfSrc].join() !== src0) this.relayout();
        if (this.view.color) this.refresh(); else { this.paintBody(true); this.paintStatus(); this.paintTotal(); }   // paintTotal: rules marked totals color the total row
    }
    /** Up to three distinct colors from a color column (by name), for the swatch of a "from" rule. */
    private srcColors(name: string): string[] {
        const k = this.cols.findIndex(x => String(x.name).trim().toLowerCase() === name.trim().toLowerCase()), out: string[] = []; if (k < 0) return out;
        const vs = this.cols[k].values; for (let i = 0; i < Math.min(vs.length, 5000) && out.length < 3; i++) { const x = fieldColor(vs[i]); if (x && !out.includes(x)) out.push(x); }
        return out;
    }
    /** Apply the new color rules at once, then store them in the report (a Service viewer cannot save, so the rules last until the page is refreshed). */
    private setRules(t: string) {
        this.cfRules = t; this.rulesChanged();
        this.rulesSent.add(t); if (this.ls && this.ro) this.lsRules = t;
        this.host.persistProperties({ merge: [{ objectName: "cf", selector: null, properties: { rules: t } }] }); this.roNote(); this.lsWrite();
    }
    private place(m: HTMLElement, th: HTMLElement) {
        const r = th.getBoundingClientRect(), o = this.root.getBoundingClientRect();
        m.style.left = Math.max(0, Math.min(r.left - o.left, o.width - 280)) + "px"; m.style.top = (r.bottom - o.top + 2) + "px";
        m.addEventListener("click", (e) => e.stopPropagation()); this.root.appendChild(m);
    }

    /**
     * Send the table's filters and search to the whole page with host.applyJsonFilter (replaces selecting the passing rows with selectionManager, which could send only 20 rows; declared as general.filter).
     *  Column-header filters = BasicFilter In per column (ANDed, at most BASIC_MAX values per column); a search (with or without column-header filters) = TupleFilter of the passing rows, at most TUPLE_MAX_ROWS rows (over that, nothing is sent).
     *  Switch off or no filter = FilterAction.remove (only if we sent one before).
     */
    private pushPage() {
        const active = this.viewActive();
        if (this.bigMode()) this.pushSelf();   // Big data: tick-list filters and search boxes also make the model filter this table (independent of the page-wide send switch).
        if (!this.sendToPage || !active) { this.pageNote.textContent = ""; this.clearPush(); return; }
        // Big-data mode with column search boxes only: send the page-wide filter as the same condition the model uses to filter the table, not a list of values from incompletely loaded rows (otherwise e.g. 100 codes from the first 299,991 rows would be sent).
        // Bookmarks store the page-wide filter but not selfFilter; this condition converts back to a search box, and reconcileSelf then has the model keep filtering.
        if (this.bigMode() && !this.view.color?.f && (!this.view.search.trim() || this.routeCol() >= 0)) {   // Color filter on the loaded rows with no condition for the model: use the visible-rows path below.
            const fs = this.selfNow(false);
            // Some conditions cannot be sent (over 30,000 values, or text typed in a numeric or date column), so the page is filtered less than the table; this must be reported.
            const want = [...this.view.filters.values()].filter(x => x.size).length + (this.csOn ? [...(this.view.cs || new Map<number, string>()).values()].filter(x => x.trim() !== "").length : 0);
            if (fs.length) { this.pageNote.textContent = fs.length < want ? T("Msg_pagePartial", "Some conditions could not be sent to the page, other visuals filter less than this table") : ""; this.selRows = new Set(); this.pagePushed = true; this.applyJson(fs.length === 1 ? fs[0] : fs); this.paintSel(); return; }
        }
        // Color filter on the loaded rows (no condition for the model): send the visible rows the same way as a search (a tuple, not converted to a covering condition).
        const cf = !!this.view.color?.f, plan = planPageFilter(this.cols, this.nCat, this.colKeys, cf ? { ...this.view, search: this.view.search.trim() ? this.view.search : "\u0001" } : this.view, this.rows, this.sx(), { complete: this.loadSt === "complete", noCover: cf });
        // Incomplete data that must send values from the loaded rows to the whole page (the condition cannot go to the model) must be reported, otherwise other visuals are silently missing rows.
        const partNote = this.loadSt === "limit" || this.loadSt === "partial" ? T("Msg_pageFromLoaded", "The page filter comes from the loaded rows and may be incomplete") : "";
        if (plan.kind === "basic" || plan.kind === "tuple") { this.pageNote.textContent = partNote || (plan.kind === "basic" && plan.values > SLOW_VALUES ? T("Msg_slowPush", "Sent {0} values to the page, other visuals may take a minute or more to update", n0(plan.values)) : ""); this.selRows = new Set(); this.pagePushed = true; this.applyJson(plan.filter); this.paintSel(); return; }
        if (plan.kind === "empty") { this.pageNote.textContent = (partNote ? partNote + "\u2003" : "") + T("Msg_pageEmpty", "No rows match, so the other visuals on this page are empty too"); this.selRows = new Set(); this.pagePushed = true; this.applyJson(plan.filter); this.paintSel(); return; }   // No matching row: the empty filter is still sent so other visuals go empty too.
        this.clearPush();
        this.pageNote.textContent = plan.kind === "over" ? (plan.reason === "values" ? T("Msg_valuesPush", "The filter on column {0} has more than {1} values, Power BI cannot accept it, so it is not sent to the page", plan.col !== undefined && this.cols[plan.col] ? this.cols[plan.col].name : "", n0(plan.cap)) : plan.reason === "incomplete" ? T("Msg_incompletePush", "Loaded data is incomplete, this search cannot be sent to the page") : T("Msg_overPush", "This search cannot be sent to the page (over {0} rows), filter by a column header instead", n0(plan.cap))) : plan.kind === "error" ? T("Msg_noTarget", "Cannot send the filter to the page (field has no column name)") : "";
    }
}
