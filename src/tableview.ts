/**
 * Converts data received through the table mapping into the same shape as categorical (categories + values), so the rest of the visual can use it unchanged.
 * Why: host.applyCustomSort lets the model sort the whole data set only for the table mapping.
 *  Measured in Desktop: with the table mapping, sorting ID descending gave first row 1,000,000; with categorical there was no sort and the first row was 1.
 * The table identity is per row. It is placed on every category column (the segment chain joins per-row arrays values, identity and objects by itself); row ids are created with withTable.
 * Per-cell objects (colors from the fx button) are moved onto the numeric columns as values[j].objects[i]. There are no highlights.
 * Speed: one pass row by row. If the rows at the start of the set are the same objects as before (the host appended segments reusing the old rows), only the new rows are converted (how = "inc").
 *  Measured in node with 300,000 rows x 15 columns: column by column 109 ms, row by row 42 ms.
 * objRows and objFirst count the rows for which the host sent objects (diagnostic: it is not known whether the host omits them or sends another shape).
 *  Identity is compared on every row (no sampling); any row that is a new object converts the whole set (how = "full"), so a stale value can never remain.
 */
import type powerbi from "powerbi-visuals-api";
type Objs = (powerbi.DataViewObjects | undefined)[];
export interface CatLike { source: powerbi.DataViewMetadataColumn; values: powerbi.PrimitiveValue[]; identity?: unknown[]; identityFields?: unknown[] }
export interface ValLike { source: powerbi.DataViewMetadataColumn; values: powerbi.PrimitiveValue[]; objects?: Objs; formats?: (string | null)[] }
export interface Adapted { categories: CatLike[]; values: ValLike[]; n: number; how: "full" | "inc"; objRows: number; objFirst: string }
const CACHE = new WeakMap<object, Adapted>();
let last: { refs: powerbi.DataViewTableRow[]; cols: powerbi.DataViewMetadataColumn[]; out: Adapted } | null = null;
const isValCol = (c: powerbi.DataViewMetadataColumn) => !!(c.roles && (c.roles.values || c.roles.totals));   // the totals role is also a value column; splitTotals separates it out
/** Format column the host adds when any measure in the visual has a dynamic format string (measure format expression or calculation group item):
 *  one extra table column right after every measure, with no queryName and no roles, holding that row's format string. It is not in metadata.columns.
 *  It is attached to the measure before it as formats[i] and never shown as a column of its own. */
const isFmtCol = (c: powerbi.DataViewMetadataColumn) => !c.queryName && !c.roles;
/** The same set (same table object, same row count) returns the cached result */
export function categoricalOfTable(t: powerbi.DataViewTable | undefined | null): Adapted | null {
    if (!t || !t.columns || !t.columns.length) return null;
    const rows = t.rows || [], n = rows.length, C = t.columns.length, cols = t.columns;
    const hit = CACHE.get(t); if (hit && hit.n === n) return hit;
    const isFmt = cols.map(isFmtCol), isVal = cols.map((c, j) => !isFmt[j] && isValCol(c));
    // Can continue from the previous set when every column is the same and rows 0 to k-1 are the same objects
    let prev: Adapted | null = null;
    if (last && last.out.n > 0 && last.out.n <= n && last.cols.length === C && last.cols.every((c, j) => c.queryName === cols[j].queryName && isValCol(c) === isVal[j])) {
        const k = last.out.n, refs = last.refs; let i = 0; while (i < k && rows[i] === refs[i]) i++;
        if (i === k) prev = last.out;
    }
    const from = prev ? prev.n : 0;
    const arrs: powerbi.PrimitiveValue[][] = new Array(C), obs: (Objs | null)[] = new Array(C).fill(null);
    let a = 0, b = 0, oc = prev ? prev.objRows : 0, of = prev ? prev.objFirst : "";
    for (let j = 0; j < C; j++) {
        if (isFmt[j]) {   // the previous set kept this column as formats of the value column before it
            const f = prev && b > 0 && isVal[j - 1] ? prev.values[b - 1].formats : undefined;
            if (f) { const v = f.slice() as powerbi.PrimitiveValue[]; v.length = n; arrs[j] = v; } else arrs[j] = new Array<powerbi.PrimitiveValue>(n);
            continue;
        }
        const p = prev ? (isVal[j] ? prev.values[b++] : prev.categories[a++]) as { values: powerbi.PrimitiveValue[]; objects?: Objs } : null;
        if (p) { const v = p.values.slice(); v.length = n; arrs[j] = v; if (p.objects) { const o = p.objects.slice(); o.length = n; obs[j] = o; } }
        else arrs[j] = new Array<powerbi.PrimitiveValue>(n);
    }
    for (let i = from; i < n; i++) {
        const r = rows[i]; for (let j = 0; j < C; j++) arrs[j][i] = r[j];
        const ro = r.objects;
        if (ro) { oc++; if (!of) { try { of = i + ":" + JSON.stringify(Array.isArray(ro) ? ro.map((x, j) => (x ? [j, x] : 0)).filter(Boolean) : ro).slice(0, 200); } catch { of = i + ":?"; } } }
        if (ro) for (let j = 0; j < C; j++) if (isVal[j] && ro[j]) { const oo = obs[j] || (obs[j] = new Array(n)); oo[i] = ro[j]; }
    }
    const categories: CatLike[] = [], values: ValLike[] = [];
    cols.forEach((col, j) => {
        const o = obs[j];
        if (isFmt[j]) { if (j > 0 && isVal[j - 1] && values.length) values[values.length - 1].formats = arrs[j].map(x => (typeof x === "string" && x ? x : null)); return; }
        if (isVal[j]) values.push(o ? { source: col, values: arrs[j], objects: o } : { source: col, values: arrs[j] });
        else categories.push({ source: col, values: arrs[j], identity: t.identity as unknown[] | undefined, identityFields: t.identityFields as unknown[] | undefined });
    });
    const out: Adapted = { categories, values, n, how: prev ? "inc" : "full", objRows: oc, objFirst: of };
    CACHE.set(t, out); last = { refs: rows.slice(), cols: cols.slice(), out };
    return out;
}

/** Splits the columns of the totals role off the value columns. The total row uses the whole-data total from a measure the user supplies (e.g. CALCULATE([Amount], ALLSELECTED(table))).
 *  Every row has the same value, so the first non-empty value is read. With no totals column the original object is returned. The result is cached per object (keeps array identity stable for the identity-comparison chain) */
type CatIn = { categories?: unknown; values?: ArrayLike<{ source: powerbi.DataViewMetadataColumn; values: ArrayLike<powerbi.PrimitiveValue> }> } | undefined;
const SPLIT = new WeakMap<object, { c: unknown; tot: powerbi.PrimitiveValue[]; names: string[] }>();
export function splitTotals<C extends CatIn>(c: C): { c: C; tot: powerbi.PrimitiveValue[]; names: string[] } {
    if (!c || !c.values) return { c, tot: [], names: [] };
    const hit = SPLIT.get(c); if (hit) return hit as { c: C; tot: powerbi.PrimitiveValue[]; names: string[] };
    const vs = Array.from(c.values), isT = vs.map(v => !!(v.source.roles && v.source.roles.totals && !v.source.roles.values));   // the same measure in Values and Totals arrives as one column with both roles: keep it as a value (its per-row value is not a grand total)
    let out: { c: C; tot: powerbi.PrimitiveValue[]; names: string[] };
    if (!isT.some(Boolean)) out = { c, tot: [], names: [] };
    else {
        const tc = vs.filter((_, i) => isT[i]);
        const tot = tc.map(v => { const a = v.values; for (let i = 0; i < a.length; i++) if (a[i] !== null && a[i] !== undefined) return a[i]; return null; });
        out = { c: Object.assign({}, c, { values: vs.filter((_, i) => !isT[i]) }) as C, tot, names: tc.map(v => v.source.displayName) };
    }
    SPLIT.set(c, out); return out;
}

/** Matches totals to value columns by name first (users may reorder the Values well but not the Totals well, which used to put a total on the wrong column).
 *  Core of a name = the name without its aggregation prefix (Sum of, Average of, ...) and without generic words (All, Total, ...). Equal word sets and exactly one match = a pair.
 *  No name matches at all = fall back to positional order. Some match = the unmatched ones get no total (no guessing) */
const AGG_PRE = /^(sum|average|avg|count|distinct count|countd|min|max|median|ผลรวม|ค่าเฉลี่ย|จำนวน|ต่ำสุด|สูงสุด)\s*(of|ของ)\s+/i;
const STOP = new Set(["all", "total", "totals", "grand", "overall", "sum", "avg", "average", "count", "min", "max", "ทั้งหมด", "รวม", "ยอดรวม", "ทั้งข้อมูล"]);
/** Thai has no spaces between words, so a total word is glued to the name ("ยอดขายรวม", "รวมกำไร"): strip it from either end of a token (longest first). */
const TH_TOT = ["ทั้งข้อมูล", "ทั้งหมด", "ยอดรวม", "รวม"];
const thaiCut = (w: string): string => { for (const t of TH_TOT) { if (w.length > t.length && w.endsWith(t)) return w.slice(0, -t.length); if (w.length > t.length && w.startsWith(t)) return w.slice(t.length); } return w; };
const thaiTot = (w: string): boolean => thaiCut(w) !== w;
const coreOf = (n: string) => String(n ?? "").trim().replace(AGG_PRE, "").toLowerCase().split(/[^\p{L}\p{M}\p{N}]+/u).map(thaiCut).filter(w => w && !STOP.has(w)).sort().join(" ");
/** Aggregation named in a column name, as a prefix ("Average of X") or as a word ("X avg all"); "" = none. Used only to tell apart value columns that share a core name. */
const AGG_WORD: Record<string, string> = { sum: "sum", "ผลรวม": "sum", average: "avg", avg: "avg", "ค่าเฉลี่ย": "avg", count: "count", "จำนวน": "count", countd: "dcount", min: "min", "ต่ำสุด": "min", max: "max", "สูงสุด": "max", median: "median" };
const aggOf = (n: string) => {
    const x = String(n ?? "").trim().toLowerCase(), m = AGG_PRE.exec(x);
    if (m) return /^distinct/.test(m[1]) ? "dcount" : AGG_WORD[m[1]] || m[1];
    const w = x.split(/[^\p{L}\p{M}\p{N}]+/u).map(t => AGG_WORD[t]).filter(Boolean); return w.length === 1 ? w[0] : "";
};
export function totalsFor(valNames: string[], totNames: string[], totVals: powerbi.PrimitiveValue[]): { vals: (powerbi.PrimitiveValue | null)[]; src: (string | null)[] } {
    const vc = valNames.map(coreOf), tc = totNames.map(coreOf), va = valNames.map(aggOf), ta = totNames.map(aggOf);
    // A total pairs with a value column when the core names match and nothing else claims it. Several value columns with the same core (Sum of X, Average of X): the aggregation word must match too, otherwise none of them gets it (a sum must never show under an average).
    const pick = vc.map((c, i) => {
        if (!c) return -1; const hit = tc.map((t, j) => t === c ? j : -1).filter(j => j >= 0);
        if (vc.filter(x => x === c).length === 1 && hit.length === 1) return hit[0];
        const h2 = hit.filter(j => va[i] && ta[j] === va[i]); return h2.length === 1 ? h2[0] : -1;
    });
    for (let i = 0; i < pick.length; i++) if (pick[i] >= 0 && pick.indexOf(pick[i]) !== i) { const j = pick[i]; for (let k = 0; k < pick.length; k++) if (pick[k] === j) pick[k] = -1; }
    const any = pick.some(j => j >= 0) || vc.some(c => c && tc.includes(c));   // a name relation exists (even an ambiguous one): never fall back to position
    const idx = any ? pick : valNames.map((_, i) => i < totVals.length ? i : -1);
    return { vals: idx.map(j => j >= 0 ? totVals[j] ?? null : null), src: idx.map(j => j >= 0 ? totNames[j] ?? null : null) };
}

/** Totals from a visual calculation: in Desktop, `COLLAPSEALL([Rows], ROWS)` returns 1,000,000 on every row, but Power BI puts it in the Values well (it cannot be moved to the Totals well).
 *  A value column is moved to totals when (1) its name contains a totals word, (2) its core name matches exactly one other value column, and (3) all loaded rows have the same value (the user does not need an ALLSELECTED measure).
 *  If not all three hold it is not moved (protects ordinary constant columns such as a target). Returns the same shape as splitTotals */
const TOT_WORD = new Set(["all", "total", "totals", "grand", "overall", "ทั้งหมด", "รวม", "ยอดรวม", "ทั้งข้อมูล"]);
const PROMO = new WeakMap<object, { c: unknown; tot: powerbi.PrimitiveValue[]; names: string[] }>();
export function promoteTotals<C extends CatIn>(c: C): { c: C; tot: powerbi.PrimitiveValue[]; names: string[] } {
    if (!c || !c.values) return { c, tot: [], names: [] };
    const hit = PROMO.get(c); if (hit) return hit as { c: C; tot: powerbi.PrimitiveValue[]; names: string[] };
    const vs = Array.from(c.values), cores = vs.map(v => coreOf(v.source.displayName));
    const isT = vs.map((v, i) => {
        const words = String(v.source.displayName ?? "").toLowerCase().split(/[^\p{L}\p{M}\p{N}]+/u);
        if (!words.some(w => TOT_WORD.has(w) || thaiTot(w)) || !cores[i]) return false;
        if (cores.filter((x, j) => j !== i && x === cores[i]).length !== 1) return false;
        const a = v.values; if (!a.length) return true; const f = a[0];   // 0 rows (filtered to empty) still moves, so the column set does not flip back and forth
        for (let k = 1; k < a.length; k++) if (a[k] !== f) return false;
        return true;
    });
    let out: { c: C; tot: powerbi.PrimitiveValue[]; names: string[] };
    if (!isT.some(Boolean)) out = { c, tot: [], names: [] };
    else out = { c: Object.assign({}, c, { values: vs.filter((_, i) => !isT[i]) }) as C, tot: vs.filter((_, i) => isT[i]).map(v => v.values[0]), names: vs.filter((_, i) => isT[i]).map(v => v.source.displayName) };
    PROMO.set(c, out); return out;
}
