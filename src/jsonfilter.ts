"use strict";

/**
 * jsonfilter.ts: page-wide filters and row clicks through host.applyJsonFilter (pure logic, touches neither the DOM nor Power BI).
 * Basis: limits measured in Desktop with a test visual.
 *  - Column header filter = one BasicFilter In per column, sent as a single array (AND), at most 30,000 values per column (what the host accepts)
 *  - Search and row click = TupleFilter over every category column of the row, capped at 2,000 rows (4,069 worked in Desktop, 4,603 crashed)
 *  - Never send empty values (the host reports "Data shapes must contain at least one group"): when there is nothing to send, clear with FilterAction.remove
 */
import { Col, Prim, View, SearchIndex, key, visibleRows, colConds, colCondOk, colKindOf, ColCond, NOT_KEY, passKey, rawOfKey, foldText } from "./logic";

export type Cell = string | number | boolean | null;
export interface Target { table: string; column: string; }

// Concatenated because the lint rule powerbi-visuals/no-http-string forbids http:// literals, but this value is a Power BI schema identifier
export const BASIC_SCHEMA = "http" + "://powerbi.com/product/schema#basic";
export const TUPLE_SCHEMA = "http" + "://powerbi.com/product/schema#tuple";
export const ADVANCED_SCHEMA = "http" + "://powerbi.com/product/schema#advanced";
export const FILTER_TYPE_BASIC = 1, FILTER_TYPE_TUPLE = 6, FILTER_TYPE_ADVANCED = 0;
/** Row cap for a TupleFilter (4,069 rows worked in Desktop, 4,603 crashed) */
export const TUPLE_MAX_ROWS = 2000;
/** Max values in one BasicFilter = what the host accepts (with a 1-million-row model 30,000 values worked, 50,000 failed with
 *  "The maximum number of values in an In filter operator is 30000"). Counts the values actually sent (blank = null and "" are two values) */
export const BASIC_MAX = 30000;
/** Above this many values other visuals respond slowly (measured in Desktop: 20,000 values 26 s, 30,000 values 92 s; the engine takes about 0.2 s, the delay is in the host) */
export const SLOW_VALUES = 10000;

/** queryName of a column = "<table>.<column>"; the table name may contain spaces but no dot. Null when it cannot be parsed */
export function parseTarget(queryName: string): Target | null {
    const i = queryName.indexOf(".");
    if (i <= 0 || i === queryName.length - 1) return null;
    return { table: queryName.slice(0, i), column: queryName.slice(i + 1) };
}

/** Cell value -> value usable in a filter (empty, NaN or invalid date = null; date = UTC ISO string) */
export function cellOf(v: unknown): Cell {
    if (v === null || v === undefined) return null;
    if (v instanceof Date) return isNaN(v.getTime()) ? null : v.toISOString();
    if (typeof v === "number") return isNaN(v) ? null : (v === 0 ? 0 : v);
    if (typeof v === "boolean" || typeof v === "string") return v;
    return String(v);
}

export interface BasicFilterJson { $schema: string; target: Target; filterType: number; operator: "In" | "NotIn"; values: Cell[]; requireSingleSelection: boolean; }
/** Same shape as new BasicFilter(target, "In" | "NotIn", values).toJSON() in powerbi-models 2.2.0 */
export function basicFilter(t: Target, values: ReadonlyArray<Cell>, operator: "In" | "NotIn" = "In"): BasicFilterJson {
    return { $schema: BASIC_SCHEMA, target: { table: t.table, column: t.column }, filterType: FILTER_TYPE_BASIC, operator, values: values.slice(), requireSingleSelection: false };
}
export interface AdvCond { operator: "Contains" | "Is" | "StartsWith" | "GreaterThan" | "GreaterThanOrEqual" | "LessThan" | "LessThanOrEqual" | "IsBlank" | "IsNotBlank"; value?: string | number; }
export interface AdvancedFilterJson { $schema: string; target: Target; filterType: number; logicalOperator: "And" | "Or"; conditions: AdvCond[]; }
/** Same shape as new AdvancedFilter(target, "And", conditions).toJSON() in powerbi-models (the filter API docs list Contains, LessThan, ... as usable with applyJsonFilter) */
export function advancedFilter(t: Target, conds: AdvCond[]): AdvancedFilterJson {
    return { $schema: ADVANCED_SCHEMA, target: { table: t.table, column: t.column }, filterType: FILTER_TYPE_ADVANCED, logicalOperator: "And", conditions: conds.map(c => "value" in c && c.value !== undefined ? { operator: c.operator, value: c.value } : { operator: c.operator }) };
}
export type PageJson = BasicFilterJson | AdvancedFilterJson;
export interface TupleFilterJson { $schema: string; target: Target[]; filterType: number; operator: "In"; values: { value: Cell }[][]; }
/** Same shape as new TupleFilter(targets, "In", values).toJSON() in powerbi-models 2.2.0 */
export function tupleFilter(targets: Target[], tuples: ReadonlyArray<ReadonlyArray<Cell>>): TupleFilterJson {
    return { $schema: TUPLE_SCHEMA, target: targets.map(t => ({ table: t.table, column: t.column })), filterType: FILTER_TYPE_TUPLE, operator: "In", values: tuples.map(t => t.map(v => ({ value: v }))) };
}

/** Key of a cell value (type + value): null, empty string, number and text never collide */
export function cellKey(c: Cell): string { return c === null ? "n" : typeof c === "number" ? "d" + c : typeof c === "boolean" ? "b" + c : "s" + c; }
/** Key of a tuple (joined with a separator that cannot occur in data) */
export function tupleKey(t: ReadonlyArray<Cell>): string { return t.map(cellKey).join("\u0001"); }
/** Removes rows identical in every column (keeps the order of first occurrence) */
export function dedupeTuples(tuples: Cell[][]): Cell[][] {
    const seen = new Set<string>(), out: Cell[][] = [];
    for (const t of tuples) { const k = tupleKey(t); if (!seen.has(k)) { seen.add(k); out.push(t); } }
    return out;
}

/** Targets of every category column (in order); null if any column cannot be parsed */
export function catTargets(colKeys: ReadonlyArray<string>, nCat: number): Target[] | null {
    const t: Target[] = [];
    for (let i = 0; i < nCat; i++) { const x = parseTarget(colKeys[i] || ""); if (!x) return null; t.push(x); }
    return t.length ? t : null;
}
export function tupleOfRow(cols: Col[], nCat: number, row: number): Cell[] { const o: Cell[] = []; for (let c = 0; c < nCat; c++) o.push(cellOf(cols[c].values[row])); return o; }

export type PagePlan =
    | { kind: "none" }
    | { kind: "empty"; filter: AdvancedFilterJson }   // a table with 0 rows = the whole page goes empty accordingly (dropping the filter would bring the cards back to the full count)
    | { kind: "over"; cap: number; reason: "nocover" | "incomplete" | "values"; col?: number }
    | { kind: "error"; why: string }
    | { kind: "basic"; filter: PageJson | PageJson[]; values: number; how: "header" | "cover1" | "cover2" | "contains" }
    | { kind: "tuple"; filter: TupleFilterJson; tuples: number; rows: number };
/** listMax = value lists up to this size use Basic before conditions (default SLOW_VALUES); noCover = disables turning a search into Basic and Contains (used to test the tuple path) */
export interface PlanOpts { complete?: boolean; basicMax?: number; tupleCap?: number; noCover?: boolean; listMax?: number }

/** Values to put in the Basic filter of column c, for each distinct value k where ok(k) holds (blank = null, plus the empty string if the column has one; date = ISO of every real time sharing the same key) */
/** Filter values of every key in a tick set: loaded values through valuesOf (blank = null, date = ISO of the real time), plus keys that are not in the loaded rows
 *  (pasted in the menu, or dropped from the load by another filter) decoded with rawOfKey so the model looks them up in the whole data. NOT_KEY itself is skipped. */
function setValues(cols: Col[], idx: SearchIndex, c: number, set: ReadonlySet<string>): Cell[] {
    const u = idx.colIx(c).u, vals = valuesOf(cols, idx, c, k => set.has(key(u[k])));
    const have = new Set<string>(); for (let k = 0; k < u.length; k++) have.add(key(u[k]));
    for (const k of set) {
        if (k === NOT_KEY || have.has(k)) continue;
        const r = rawOfKey(k); if (r === undefined) continue;
        vals.push(r instanceof Date ? r.toISOString() : r as Cell);
    }
    return vals;
}
function valuesOf(cols: Col[], idx: SearchIndex, c: number, ok: (k: number) => boolean): Cell[] {
    const ci = idx.colIx(c), vals: Cell[] = []; let blank = false, hasDate = false;
    for (let k = 0; k < ci.u.length; k++) {
        if (!ok(k)) continue; const u = ci.u[k];
        if (key(u) === "\u0000") { blank = true; continue; }
        if (u instanceof Date) { hasDate = true; continue; }
        vals.push(cellOf(u));
    }
    if (hasDate) { const seen = new Set<string>(), vs = cols[c].values; for (let i = 0; i < vs.length; i++) { const v = vs[i]; if (v instanceof Date && !isNaN(v.getTime()) && ok(ci.ix[i])) seen.add(v.toISOString()); } for (const x of seen) vals.push(x); }
    if (blank) { vals.push(null); const vs = cols[c].values; for (let i = 0; i < vs.length; i++) if (vs[i] === "") { vals.push(""); break; } }
    return vals;
}

/** Power BI's Contains (case-insensitivity not yet proven in Desktop): the raw text value contains the word, compared in lower case */
function hostContains(u: Prim, raw: string, mode?: "eq" | "pre"): boolean { if (typeof u !== "string") return false; const a = u.toLowerCase(), b = raw.toLowerCase(); return mode === "eq" ? a === b : mode === "pre" ? a.startsWith(b) : a.includes(b); }
/** Text condition -> AdvancedFilter operator (=word is Is, word* is StartsWith, anything else Contains) */
export function textOp(mode?: "eq" | "pre"): "Is" | "StartsWith" | "Contains" { return mode === "eq" ? "Is" : mode === "pre" ? "StartsWith" : "Contains"; }
/**
 * Per-column search box -> a condition for which Power BI returns exactly the rows the table shows. Each distinct value of the column is checked before sending; not exact = null (send the value list instead).
 *  Text: a text-only column, and for every distinct value the table result (text is shown folded) equals Contains on the raw value.
 *  Number: a number-only column; a column with blanks combined with a range that includes 0 = null (Power BI compares a blank as 0).
 *  Date: not sent as a condition (the time zone of the filter value is not proven).
 */
function condJson(cols: Col[], c: number, cond: ColCond, ok: Uint8Array, idx: SearchIndex): AdvCond[] | null {
    const u = idx.colIx(c).u, kind = colKindOf(cols[c]);
    if (cond.kind === "text") {
        if (kind !== "text") return null;
        for (let k = 0; k < u.length; k++) { const v = u[k]; if (v !== null && v !== undefined && v !== "" && typeof v !== "string") return null; if ((ok[k] === 1) !== hostContains(v, cond.raw, cond.mode)) return null; }
        return [{ operator: textOp(cond.mode), value: cond.raw }];
    }
    if (cond.kind === "num" && kind === "num") {
        let blank = false; for (let k = 0; k < u.length; k++) if (key(u[k]) === "\u0000") { blank = true; break; }
        const zeroIn = (cond.lo === null || (cond.loInc ? 0 >= cond.lo : 0 > cond.lo)) && (cond.hi === null || (cond.hiInc ? 0 <= cond.hi : 0 < cond.hi));
        if (blank && zeroIn) return null;
        const out: AdvCond[] = [];
        if (cond.lo !== null) out.push({ operator: cond.loInc ? "GreaterThanOrEqual" : "GreaterThan", value: cond.lo });
        if (cond.hi !== null) out.push({ operator: cond.hiInc ? "LessThanOrEqual" : "LessThan", value: cond.hi });
        return out.length ? out : null;
    }
    return null;
}

/**
 * Plan for sending the table's filters to the whole page
 *  - no filter or search = none
 *  - column header filter = one BasicFilter In per column (a single array = AND); a selected blank = null (plus the empty string if the column has one); with complete data and fewer unselected values = NotIn (no blank in the list)
 *  - search: the value cap must not be the main path. It is first turned into a BasicFilter value set that covers exactly (a. one column whose values for the passing rows can never cover extra rows, choosing the smallest |V|; b. a pair of columns ANDed, verified on the real data before sending).
 *    Otherwise a TupleFilter of the passing rows (up to tupleCap); beyond every route = over (nothing sent). With incomplete data (complete=false) never claim an exact cover: use a Tuple up to the cap, or over/incomplete.
 *    "Exact cover" = the rows of the whole table (after header filters) whose values fall in the sent sets are exactly the passing rows (counts are equal).
 */
export function planPageFilter(cols: Col[], nCat: number, colKeys: ReadonlyArray<string>, view: View, rows: number[], idx: SearchIndex, opts: PlanOpts = {}): PagePlan {
    const complete = opts.complete !== false, basicMax = opts.basicMax ?? BASIC_MAX, listMax = Math.min(opts.listMax ?? SLOW_VALUES, basicMax), tupleCap = opts.tupleCap ?? TUPLE_MAX_ROWS, hasSearch = view.search.trim() !== "";
    const ccs = colConds(cols, view);
    if (view.filters.size === 0 && !hasSearch && ccs.length === 0) return { kind: "none" };
    // A table with no matching rows = send a blocking filter so the whole page goes empty accordingly. No data from the start (e.g. filter required before showing) = send nothing, otherwise the page would be blocked before the user has filtered
    const empty = (): PagePlan => { const b = cols.length && cols[0].values.length > 0 ? blockFilterOf(cols, colKeys) : null; return b ? { kind: "empty", filter: b } : { kind: "none" }; };
    // ---- column header filters
    const hdr = new Map<number, BasicFilterJson>(); let hv = 0;
    for (const [ci, set] of [...view.filters].sort((a, b) => a[0] - b[0])) {
        if (ci >= nCat) return { kind: "error", why: "filter on measure column" };
        const tg = parseTarget(colKeys[ci] || ""); if (!tg) return { kind: "error", why: "target of column " + ci };
        const u = idx.colIx(ci).u, selected = (k: number) => passKey(set, key(u[k]));
        let nSel = 0, nOth = 0, othBlank = false; for (let k = 0; k < u.length; k++) { if (selected(k)) nSel++; else { nOth++; if (key(u[k]) === "\u0000") othBlank = true; } }
        // Exclusion set (select-all then untick) on incomplete data: what the user excluded is known exactly, so send NotIn of it; an In of the loaded values would drop every value not loaded yet from the other visuals
        if (!complete && set.has(NOT_KEY)) { const ex = setValues(cols, idx, ci, set); if (!ex.length) continue; if (ex.length <= basicMax) { hdr.set(ci, basicFilter(tg, ex, "NotIn")); hv += ex.length; continue; } }
        if (nSel === 0) return empty();   // the selected values no longer exist in the data, so there is nothing to send (never send empty values)
        if (complete && nOth > 0 && nOth < nSel && !othBlank) { const vals = valuesOf(cols, idx, ci, k => !selected(k)); if (vals.length && vals.length <= basicMax) { hdr.set(ci, basicFilter(tg, vals, "NotIn")); hv += vals.length; continue; } }
        if (nOth === 0 && complete && !hasSearch) continue;   // every value selected = no restriction
        const vals = valuesOf(cols, idx, ci, selected);
        if (!vals.length) return empty();
        if (vals.length > basicMax) return { kind: "over", cap: basicMax, reason: "values", col: ci };
        hdr.set(ci, basicFilter(tg, vals)); hv += vals.length;
    }
    // ---- per-column search boxes: a condition verified as exact = AdvancedFilter; not exact, or the same column also has ticks = the list of values passing both
    const adv = new Map<number, AdvancedFilterJson>();
    for (const x of ccs) {
        if (x.c >= nCat) return { kind: "error", why: "filter on measure column" };
        const tg = parseTarget(colKeys[x.c] || ""); if (!tg) return { kind: "error", why: "target of column " + x.c };
        const ok = colCondOk(cols, x.c, x.cond, idx), set = view.filters.get(x.c), u = idx.colIx(x.c).u;
        let nOk = 0; for (let k = 0; k < ok.length; k++) nOk += ok[k];
        // Value lists up to listMax use the established path (Basic is proven in Desktop); conditions are used when the list would be slow or over the cap (Contains is not yet proven in Desktop)
        const conds = set || nOk <= listMax ? null : condJson(cols, x.c, x.cond, ok, idx);
        if (conds) { adv.set(x.c, advancedFilter(tg, conds)); continue; }
        const pass = (k: number) => ok[k] === 1 && (!set || passKey(set, key(u[k])));
        const vals = valuesOf(cols, idx, x.c, pass);
        if (!vals.length) return empty();
        if (vals.length > basicMax) return { kind: "over", cap: basicMax, reason: "values", col: x.c };
        const old = hdr.get(x.c); if (old) hv -= old.values.length;
        hdr.set(x.c, basicFilter(tg, vals)); hv += vals.length;
    }
    const merged = (extra?: [number, PageJson]): PageJson[] => { const m = new Map<number, PageJson>([...hdr, ...adv]); if (extra) m.set(extra[0], extra[1]); return [...m].sort((a, b) => a[0] - b[0]).map(x => x[1]); };
    const headerPlan = (): PagePlan => { const f = merged(); return f.length ? { kind: "basic", filter: f.length === 1 ? f[0] : f, values: hv, how: "header" } : { kind: "none" }; };
    if (!hasSearch) return headerPlan();
    // ---- whole-table search
    if (rows.length === 0) return empty();
    const base = visibleRows(cols, cols.length ? cols[0].values.length : 0, { filters: view.filters, search: "", sorts: [], cs: view.cs }, idx);
    if (rows.length === base.length) return headerPlan();   // the search removes no rows
    // A whole-table search whose matched rows are exactly the rows where one text column contains the word (Contains on the raw value) = send Contains on that column, so the value cap does not apply
    const tryContains = (): PagePlan | null => {
        if (!complete || opts.noCover) return null;
        const raw = view.search.trim(), nR = rows.length;
        for (let c = 0; c < nCat; c++) {
            if (hdr.has(c) || adv.has(c) || colKindOf(cols[c]) !== "text") continue;
            const tg = parseTarget(colKeys[c] || ""); if (!tg) continue;
            const ci = idx.colIx(c), hit = new Uint8Array(ci.u.length); let any = false, bad = false;
            for (let k = 0; k < ci.u.length; k++) { const v = ci.u[k]; if (v !== null && v !== undefined && v !== "" && typeof v !== "string") { bad = true; break; } if (hostContains(v, raw)) { hit[k] = 1; any = true; } }
            if (bad || !any) continue;
            let allIn = true; for (let q = 0; q < nR; q++) if (!hit[ci.ix[rows[q]]]) { allIn = false; break; }
            if (!allIn) continue;
            let cnt = 0; for (let q = 0; q < base.length; q++) if (hit[ci.ix[base[q]]]) cnt++;
            if (cnt !== nR) continue;
            const f = merged([c, advancedFilter(tg, [{ operator: "Contains", value: raw }])]);
            return { kind: "basic", filter: f.length === 1 ? f[0] : f, values: hv, how: "contains" };
        }
        return null;
    };
    const tryCover = (lim: number): PagePlan | null => {
        if (!complete || opts.noCover) return null;
        const nR = rows.length;
        const cand: { c: number; ok: Uint8Array; size: number; vals: number }[] = [];
        for (let c = 0; c < nCat; c++) {
            if (!parseTarget(colKeys[c] || "")) continue;
            const ci = idx.colIx(c), ok = new Uint8Array(ci.u.length); let size = 0;
            for (let q = 0; q < nR; q++) { const k = ci.ix[rows[q]]; if (!ok[k]) { ok[k] = 1; size++; } }
            if (size > lim) continue;
            cand.push({ c, ok, size, vals: size });
        }
        cand.sort((a, b) => a.size - b.size);
        const countOne = (x: { c: number; ok: Uint8Array }) => { const ix = idx.colIx(x.c).ix; let n = 0; for (let q = 0; q < base.length; q++) if (x.ok[ix[base[q]]]) n++; return n; };
        // The values actually sent can outnumber the keys (blank = null and ""): over the cap = this set cannot be used (null)
        const build = (xs: { c: number; ok: Uint8Array }[], how: "cover1" | "cover2"): PagePlan | null => {
            const flt = new Map(hdr); let nv = hv;
            for (const x of xs) { const tg = parseTarget(colKeys[x.c]) as Target, vals = valuesOf(cols, idx, x.c, k => x.ok[k] === 1); if (vals.length > basicMax) return null; const old = flt.get(x.c); if (old) nv -= old.values.length; flt.set(x.c, basicFilter(tg, vals)); nv += vals.length; }
            const m2 = new Map<number, PageJson>([...flt, ...adv]); for (const x of xs) m2.set(x.c, flt.get(x.c) as BasicFilterJson);
            const f = [...m2].sort((a, b) => a[0] - b[0]).map(y => y[1]); return { kind: "basic", filter: f.length === 1 ? f[0] : f, values: nv, how };
        };
        for (const x of cand) if (countOne(x) === nR) { const b = build([x], "cover1"); if (b) return b; }
        const top = cand.slice(0, 6);   // column pairs: try only the 6 columns with the smallest value sets (15 pairs)
        const pairs: [typeof top[0], typeof top[0]][] = [];
        for (let i = 0; i < top.length; i++) for (let j = i + 1; j < top.length; j++) pairs.push([top[i], top[j]]);
        pairs.sort((p, q) => (p[0].size + p[1].size) - (q[0].size + q[1].size));
        for (const [x, y] of pairs) {
            const ixx = idx.colIx(x.c).ix, iyy = idx.colIx(y.c).ix; let n = 0;
            for (let q = 0; q < base.length; q++) { const r = base[q]; if (x.ok[ixx[r]] && y.ok[iyy[r]]) n++; }
            if (n === nR) { const b = build([x, y], "cover2"); if (b) return b; }
        }
        return null;
    };
    // Order: small value list (up to listMax) > Contains on one column > value list up to the cap > tuple
    const first = tryCover(listMax) || tryContains() || (listMax < basicMax ? tryCover(basicMax) : null); if (first) return first;
    if (rows.length > tupleCap) return { kind: "over", cap: tupleCap, reason: complete ? "nocover" : "incomplete" };
    const tg = catTargets(colKeys, nCat); if (!tg) return { kind: "error", why: "targets" };
    const tuples = dedupeTuples(rows.map(i => tupleOfRow(cols, nCat, i)));
    return { kind: "tuple", filter: tupleFilter(tg, tuples), tuples: tuples.length, rows: rows.length };
}

/** Row click: TupleFilter of the selected rows; over the cap = over; no rows = none */
export function planSelection(cols: Col[], nCat: number, colKeys: ReadonlyArray<string>, rows: number[], cap: number = TUPLE_MAX_ROWS): PagePlan {
    if (rows.length === 0) return { kind: "none" };
    if (rows.length > cap) return { kind: "over", cap, reason: "nocover" };
    const tg = catTargets(colKeys, nCat); if (!tg) return { kind: "error", why: "targets" };
    const tuples = dedupeTuples(rows.map(i => tupleOfRow(cols, nCat, i)));
    return { kind: "tuple", filter: tupleFilter(tg, tuples), tuples: tuples.length, rows: rows.length };
}

// ---------------------------------------------------------------- reading back from options.jsonFilters
export type Decoded =
    | { kind: "basic"; cols: { table: string; column: string; values: Cell[]; op: "In" | "NotIn" | "Adv"; logical?: string; conds?: AdvCond[] }[] }
    | { kind: "tuple"; targets: Target[]; tuples: Cell[][] };

type AnyFilter = { filterType?: number; operator?: string; target?: unknown; values?: unknown[]; logicalOperator?: string; conditions?: unknown[] };
/** Decodes options.jsonFilters: only BasicFilter In (possibly several) or a single TupleFilter In; any other shape or empty = null */
export function decodeFilters(jf: unknown): Decoded | null {
    if (!Array.isArray(jf) || jf.length === 0) return null;
    const all = jf as AnyFilter[];
    const isB = (f: AnyFilter) => f && f.filterType === FILTER_TYPE_BASIC && (f.operator === "In" || f.operator === "NotIn") && Array.isArray(f.values) && f.target && typeof (f.target as Target).column === "string";
    const isA = (f: AnyFilter) => f && f.filterType === FILTER_TYPE_ADVANCED && Array.isArray(f.conditions) && f.target && typeof (f.target as Target).column === "string";
    if (all.every(f => isB(f) || isA(f))) {
        return { kind: "basic", cols: all.map(f => isA(f)
            ? { table: String((f.target as Target).table ?? ""), column: (f.target as Target).column, values: [], op: "Adv" as const, logical: String(f.logicalOperator ?? "And"), conds: (f.conditions as AdvCond[]).map(c => ({ operator: c && c.operator, value: c && c.value }) as AdvCond) }
            : { table: String((f.target as Target).table ?? ""), column: (f.target as Target).column, values: (f.values as unknown[]).map(v => cellOf(v)), op: f.operator as "In" | "NotIn" }) };
    }
    if (all.length === 1 && all[0] && all[0].filterType === FILTER_TYPE_TUPLE && all[0].operator === "In" && Array.isArray(all[0].target) && Array.isArray(all[0].values)) {
        const targets = (all[0].target as Target[]).map(t => ({ table: String(t.table ?? ""), column: String(t.column ?? "") }));
        const tuples = (all[0].values as { value?: unknown }[][]).map(t => t.map(c => cellOf(c && c.value)));
        if (tuples.every(t => t.length === targets.length)) return { kind: "tuple", targets, tuples };
    }
    return null;
}

/** Canonical (sorted) form of the filters the host holds, used to tell whether they equal what we sent, ignoring order and extra properties the host adds */
export function canonOf(jf: unknown, ignoreBlank = false): string {
    const d = decodeFilters(jf); if (!d) return Array.isArray(jf) && jf.length ? "?" : "none";
    // ignoreBlank = do not count null and the empty string (the host may drop blank values when restoring state, not yet proven in Desktop); used to tell our own filters from a change made by the host
    const ck = (c: Cell) => ignoreBlank && (c === null || c === "") ? "" : cellKey(c);
    // A lone IsNotBlank filter added by selfFiltersOf comes back from the host as NotIn [null] (observed in Desktop), so treat both as the same form
    if (d.kind === "basic") return "B:" + d.cols.map(c => c.op === "Adv" && c.conds && c.conds.length === 1 && c.conds[0].operator === "IsNotBlank" ? c.table + "." + c.column + "!=" + (ignoreBlank ? "" : cellKey(null)) : c.op === "Adv" ? c.table + "." + c.column + "~" + c.logical + ":" + (c.conds || []).map(x => x.operator === "IsBlank" || x.operator === "IsNotBlank" ? x.operator : x.operator + "=" + typeof x.value + ":" + String(x.value)).sort().join("\u0002")
        : c.table + "." + c.column + (c.op === "NotIn" ? "!=" : "=") + [...new Set(c.values.map(ck))].filter(x => x !== "").sort().join("\u0002")).sort().join("\u0003");
    return "T:" + d.targets.map(t => t.table + "." + t.column).join("\u0002") + ":" + [...new Set(d.tuples.map(tupleKey))].sort().join("\u0003");
}

/**
 * Rows covered by a TupleFilter (used to paint the selected rows from the state the host returns): check each column's distinct values first, then confirm with the full tuple only for rows that pass every column.
 * Targets that do not match our category columns (different column names) cover no rows.
 */
export function rowsOfTuples(cols: Col[], nCat: number, colKeys: ReadonlyArray<string>, idx: SearchIndex, targets: Target[], tuples: Cell[][]): number[] {
    const pos: number[] = [];   // position of our column for each target
    for (const t of targets) { let f = -1; for (let c = 0; c < nCat; c++) { const x = parseTarget(colKeys[c] || ""); if (x && x.table === t.table && x.column === t.column) { f = c; break; } } if (f < 0) return []; pos.push(f); }
    const allowed = pos.map((_, j) => new Set(tuples.map(t => cellKey(t[j]))));
    const oks = pos.map((c, j) => { const ci = idx.colIx(c), ok = new Uint8Array(ci.u.length); for (let k = 0; k < ok.length; k++) { const u = ci.u[k], ks = key(u); ok[k] = ks === "\u0000" ? (allowed[j].has("n") || allowed[j].has("s") ? 1 : 0) : allowed[j].has(cellKey(cellOf(u))) ? 1 : 0; } return { ix: ci.ix, ok }; });
    const want = new Set(tuples.map(tupleKey)), out: number[] = [], n = cols.length ? cols[0].values.length : 0;
    for (let i = 0; i < n; i++) {
        let pass = true;
        for (let j = 0; j < oks.length; j++) if (!oks[j].ok[oks[j].ix[i]]) { pass = false; break; }
        if (!pass) continue;
        if (want.has(tupleKey(pos.map(c => cellOf(cols[c].values[i]))))) out.push(i);
    }
    return out;
}

/** The host turns a single-value AdvancedFilter Is (sent for a search box "=word") into a BasicFilter In [word].
 *  If the search box of that column still holds the same "=word", the filter is our own and must not turn into a value-list chip (the box text would vanish) */
export function eqEchoText(f: { op: string; values?: ReadonlyArray<unknown> }, cur: string | undefined): string | null {
    const t = (cur || "").trim();
    if (f.op !== "In" || !f.values || f.values.length !== 1 || typeof f.values[0] !== "string" || !t.startsWith("=")) return null;
    return t.slice(1) === f.values[0] ? t : null;
}

/** Column header filters from the BasicFilters the host returns -> Map of column (index) -> set of key() keys. An unknown column = null (the whole set is unusable) */
export function viewFiltersOf(d: Extract<Decoded, { kind: "basic" }>, colKeys: ReadonlyArray<string>, nCat: number, cols: Col[], idx?: SearchIndex, cur?: ReadonlyMap<number, string>): Map<number, Set<string>> | null {
    const m = new Map<number, Set<string>>();
    for (const f of d.cols) {
        if (f.op === "Adv") continue;   // conditions (per-column search boxes) are read by colSearchOf
        // NotIn [null] next to a condition on the same column = the IsNotBlank added by selfFiltersOf (the host rewrites its shape), not a tick filter
        if (f.op === "NotIn" && f.values.length > 0 && f.values.every(v => v === null) && d.cols.some(g => g.op === "Adv" && g.table === f.table && g.column === f.column)) continue;
        let ci = -1;
        for (let c = 0; c < nCat; c++) { const x = parseTarget(colKeys[c] || ""); if (x && x.table === f.table && x.column === f.column) { ci = c; break; } }
        if (ci < 0) return null;
        if (cur && eqEchoText(f as { op: string; values?: unknown[] }, cur.get(ci))) continue;   // "=word" that the host turned into In is read by colSearchOf
        const isDate = cols[ci].values.length > 0 && cols[ci].values.some(v => v instanceof Date);
        const ks = new Set(f.values.map(v => key(v === null ? null : isDate && typeof v === "string" ? new Date(v) : (v as Prim))));
        // NotIn = an exclusion set (not expanded into the values left in the loaded rows, because incomplete data would drop values that are not loaded yet)
        if (f.op === "NotIn") { ks.add(NOT_KEY); m.set(ci, ks); } else m.set(ci, ks);
    }
    return m;
}

/** AdvancedFilter returned by the host -> text of the per-column search box (a single Contains = that word, a numeric range = a..b or >=a, etc.); shapes that cannot be converted are skipped */
export function colSearchOf(d: Extract<Decoded, { kind: "basic" }>, colKeys: ReadonlyArray<string>, nCat: number, cur?: ReadonlyMap<number, string>): Map<number, string> {
    const m = new Map<number, string>(), sym: Record<string, string> = { GreaterThan: ">", GreaterThanOrEqual: ">=", LessThan: "<", LessThanOrEqual: "<=" };
    for (const f of d.cols) {
        if (cur && f.op === "In") { let cj = -1; for (let c = 0; c < nCat; c++) { const x = parseTarget(colKeys[c] || ""); if (x && x.table === f.table && x.column === f.column) { cj = c; break; } }
            const e = cj >= 0 ? eqEchoText(f as { op: string; values?: unknown[] }, cur.get(cj)) : null; if (e) { m.set(cj, e); continue; } }
        if (f.op !== "Adv" || f.logical !== "And" || !f.conds || !f.conds.length) continue;
        const cs0 = f.conds.filter(c => c.operator !== "IsNotBlank"); if (!cs0.length) continue;   // the IsNotBlank added by selfFiltersOf is not part of the search text
        let ci = -1; for (let c = 0; c < nCat; c++) { const x = parseTarget(colKeys[c] || ""); if (x && x.table === f.table && x.column === f.column) { ci = c; break; } }
        if (ci < 0) continue;
        const cs = cs0;
        if (cs.length === 1 && cs[0].operator === "Contains" && typeof cs[0].value === "string") { m.set(ci, cs[0].value); continue; }
        if (cs.length === 1 && cs[0].operator === "Is" && typeof cs[0].value === "string") { m.set(ci, "=" + cs[0].value); continue; }   // Is = exact match (=word)
        if (cs.length === 1 && cs[0].operator === "StartsWith" && typeof cs[0].value === "string") { m.set(ci, cs[0].value + "*"); continue; }
        // Date range sent by selfFiltersOf (GreaterThanOrEqual the first day, LessThan midnight after the last day) -> dd/mm/yyyy..dd/mm/yyyy, >=day, <=day
        const isoD = (v: unknown) => typeof v === "string" && /^\d{4}-\d{2}-\d{2}T/.test(v) && !isNaN(new Date(v).getTime());
        if (cs.every(c => isoD(c.value) && (c.operator === "GreaterThanOrEqual" || c.operator === "LessThan"))) {
            const p2 = (x: number) => (x < 10 ? "0" : "") + x, day = (d: Date) => `${p2(d.getDate())}/${p2(d.getMonth() + 1)}/${d.getFullYear()}`;
            const lo = cs.find(c => c.operator === "GreaterThanOrEqual"), hi = cs.find(c => c.operator === "LessThan");
            const hiD = hi ? (() => { const d = new Date(hi.value as string); return new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1); })() : null;
            if (cs.length === 2 && lo && hiD) m.set(ci, day(new Date(lo.value as string)) + ".." + day(hiD));
            else if (cs.length === 1 && lo) m.set(ci, ">=" + day(new Date(lo.value as string)));
            else if (cs.length === 1 && hiD) m.set(ci, "<=" + day(hiD));
            continue;
        }
        if (!cs.every(c => typeof c.value === "number" && sym[c.operator])) continue;
        if (cs.length === 1) { m.set(ci, sym[cs[0].operator] + cs[0].value); continue; }
        const lo = cs.find(c => c.operator === "GreaterThanOrEqual"), hi = cs.find(c => c.operator === "LessThanOrEqual");
        if (cs.length === 2 && lo && hi) m.set(ci, lo.value + ".." + hi.value);
    }
    return m;
}

/** The blank date Power BI compares with = 30/12/1899 (date value 0), local time, like the range bounds parseColSearch produces */
const BLANK_DATE = new Date(1899, 11, 30).getTime();
/** Big-data mode: search boxes under the column headers -> one AdvancedFilter per column, for general.selfFilter (the model filters this table only, not other visuals).
 *  Text = Contains the typed word (Power BI ignores case); number = greater than / less than; date = a range of local midnights expressed in UTC; a text search on a number or date column is not sent */
export function selfFiltersOf(cols: Col[], colKeys: ReadonlyArray<string>, v: View, idx?: SearchIndex, route: number = -1): PageJson[] {
    const out: PageJson[] = [];
    // A whole-table search found in only one column (searchRouteOf) = Contains on that column; a column that already has its own search box is not added again
    const rq = v.search.trim(), rt = route >= 0 && rq && !(v.cs?.get(route) || "").trim() ? parseTarget(colKeys[route] || "") : null;
    if (rt) out.push(advancedFilter(rt, [{ operator: "Contains", value: rq }]));
    for (const { c, cond } of colConds(cols, v)) {
        const col = cols[c], t = parseTarget(colKeys[c] || "");
        if (!col || col.isMeasure || !t) continue;
        const kind = colKindOf(col);
        let conds: AdvCond[] = [];
        if (cond.kind === "text" && kind === "text") conds = [{ operator: textOp(cond.mode), value: cond.raw }];
        else if (cond.kind === "num") {
            if (cond.lo !== null) conds.push({ operator: cond.loInc ? "GreaterThanOrEqual" : "GreaterThan", value: cond.lo });
            if (cond.hi !== null) conds.push({ operator: cond.hiInc ? "LessThanOrEqual" : "LessThan", value: cond.hi });
        }
        else if (cond.kind === "date" && kind === "date") {
            // Local midnight expressed in UTC (a date filter from a custom visual must be sent this way); the upper bound is exclusive, so the last day is fully included even if the column carries a time
            if (cond.lo !== null) conds.push({ operator: "GreaterThanOrEqual", value: new Date(cond.lo).toISOString() });
            if (cond.hi !== null) conds.push({ operator: "LessThan", value: new Date(cond.hi).toISOString() });
        }
        // Power BI compares a blank as 0 (blank date = 30/12/1899), so a range covering that value also returns blank rows, while the in-memory table drops blanks.
        //   Fix: add IsNotBlank so both sides count the same rows (measured in Desktop: a range ending 31/12/2022 gave 251,164 on the card vs 241,164 in the table; "=0" gave 14,285 vs 0).
        //   One-sided range = a second condition inside the same filter; two-sided range (both condition slots already used) = a separate IsNotBlank filter on the same column
        const blankIn = cond.kind === "num" && kind !== "text" ? (cond.lo === null || (cond.loInc ? 0 >= cond.lo : 0 > cond.lo)) && (cond.hi === null || (cond.hiInc ? 0 <= cond.hi : 0 < cond.hi))
            : cond.kind === "date" && kind === "date" ? (cond.lo === null || cond.lo <= BLANK_DATE) && (cond.hi === null || cond.hi > BLANK_DATE) : false;
        if (conds.length) { if (blankIn && conds.length === 1) conds.push({ operator: "IsNotBlank" }); out.push(advancedFilter(t, conds)); if (blankIn && conds.length === 2 && conds[1].operator !== "IsNotBlank") out.push(advancedFilter(t, [{ operator: "IsNotBlank" }])); }
    }
    // Tick filters (need the search index) = BasicFilter In with the real ticked values (blank = null, date = ISO of the real time, same as the page-wide send); over BASIC_MAX values nothing is sent (filtering stays local)
    if (idx) for (const [c, set] of [...v.filters].sort((a, b) => a[0] - b[0])) {
        const col = cols[c], t = parseTarget(colKeys[c] || "");
        if (!col || col.isMeasure || !t || !set.size) continue;
        // An exclusion set (NOT_KEY) = NotIn of the values that were unticked; a normal set = In of the ticked values
        const neg = set.has(NOT_KEY), vals = setValues(cols, idx, c, set);
        if (vals.length && vals.length <= BASIC_MAX) out.push(basicFilter(t, vals, neg ? "NotIn" : "In"));
    }
    return out;
}

/** Whole-table search when the data is incomplete: if the word is found in only one column of the loaded rows, and that column is a row text column (not a numeric measure or a date),
 *  return that column index so the model searches the whole data on it (Contains, case-insensitive in Power BI). Found in several columns or none = -1 (only the loaded rows can be searched) */
export function searchRouteOf(cols: Col[], nCat: number, idx: SearchIndex, search: string): number {
    const q = foldText(search, true); if (!q.trim()) return -1;
    let hit = -1;
    for (let c = 0; c < cols.length; c++) { if (idx.foldU(c).some(x => x.includes(q))) { if (hit >= 0) return -1; hit = c; } }
    return hit >= 0 && hit < nCat && !cols[hit].isMeasure && colKindOf(cols[hit]) === "text" ? hit : -1;
}

/** Filter-before-show mode: while there is no filter, send a selfFilter that no row can pass (blank AND not blank on the first row column), so the model answers 0 rows at once
 *  instead of grouping the whole data (observed in Desktop with 100 million unfiltered rows: tempdb filled up and even the native table failed). No row column = null */
export function blockFilterOf(cols: Col[], colKeys: ReadonlyArray<string>): AdvancedFilterJson | null {
    const c = cols.findIndex(x => !x.isMeasure); if (c < 0) return null;
    const t = parseTarget(colKeys[c] || ""); if (!t) return null;
    return advancedFilter(t, [{ operator: "IsBlank" }, { operator: "IsNotBlank" }]);
}
