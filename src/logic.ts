// Pure logic for Master Table (no DOM, no Power BI access).
// Covers model-format number formatting, Excel-style per-column filters, whole-table search, multi-column sort, and distinct counts with totals.

export type Prim = string | number | boolean | Date | null | undefined;
/** How a group total can be rolled up from its child rows and still equal what Power BI computes for the whole group:
 *  sum (Sum, Count), min (Minimum, Earliest), max (Maximum, Latest).
 *  No roll means the total cannot be derived on the client (Average, Median, Count distinct, model measures) and the UI shows a dash. */
export type Roll = "sum" | "min" | "max";
export interface Col { name: string; format?: string; isMeasure: boolean; values: Prim[]; roll?: Roll; agg?: string; kind?: ColKind; url?: boolean; formats?: ReadonlyArray<string | null | undefined>; }   // url: data category is Web URL (type.misc.webUrl). kind: column type declared by Power BI, used when no non-empty value exists to inspect. agg: aggregation name shown in the UI.

/** Aggregation kind decoded from the expr the host sends with a column (expr kind 4 = aggregation; func matches the Function enum in PBIR).
 *  Do not infer it from queryName: Desktop can switch Sum to Average while queryName stays Sum(...).
 *  func 0 Sum, 1 Average, 2 Count (Distinct), 3 Minimum, 4 Maximum, 5 Count, 6 Median, 7 Standard deviation, 8 Variance (population formulas, STDEV.P and VAR.P).
 *  Other func values are unverified and get no roll. */
export const AGG = ["Sum", "Average", "Count (Distinct)", "Minimum", "Maximum", "Count", "Median", "Standard deviation", "Variance"];
export function aggOf(expr: unknown, sample: Prim[]): { roll?: Roll; agg?: string } {
    const e = expr as { kind?: number; func?: number } | undefined;
    if (!e || e.kind !== 4 || typeof e.func !== "number") return {};
    const agg = AGG[e.func] || `func ${e.func}`;
    if (e.func === 0 || e.func === 5) return { roll: "sum", agg };
    // For min/max of text, Power BI's ordering may differ from localeCompare, so only numbers and dates are rolled up on the client.
    const ok = sample.every(x => x === null || x === undefined || typeof x === "number" || x instanceof Date);
    if ((e.func === 3 || e.func === 4) && ok) return { roll: e.func === 3 ? "min" : "max", agg };
    return { agg };
}

const pad = (n: number) => String(n).padStart(2, "0");
/** Milliseconds since midnight (0 = date only). */
const tod = (v: Date) => v.getHours() * 3600000 + v.getMinutes() * 60000 + v.getSeconds() * 1000 + v.getMilliseconds();
/** Empty check used for sorting: null, undefined, "", NaN (e.g. 0/0 in DAX) and invalid dates. NaN breaks ordering in both JS and DAX, so it sorts last together with the empties. */
const isEmpty = (x: Prim) => x === null || x === undefined || x === "" || (typeof x === "number" && isNaN(x)) || (x instanceof Date && isNaN(x.getTime()));   // an invalid date counts as empty, so NaN/NaN/NaN is never displayed
/** Order-independent compensated sum (Neumaier). DAX SUM itself gives 0.125 for 1e15 + 0.1 - 1e15, so extreme values can differ from DAX in the fractional digits. */
export class Acc { s = 0; c = 0; n = 0; add(x: number) { const t = this.s + x; this.c += Math.abs(this.s) >= Math.abs(x) ? (this.s - t) + x : (x - t) + this.s; this.s = t; this.n++; } get v() { return this.s + this.c; } }

// ---------------------------------------------------------------- Measure format string parser (mirrors native Power BI formatting rules)
export interface Fmt {
    prefix: string; suffix: string; minDec: number; maxDec: number; pct: boolean; group: boolean; scale: number;
    /** Divide by 1,000 this many times (commas at the end of the integer part followed by the decimal point or the end of the section). */
    div?: number;
    /** Scientific notation (0.00E+00): plus = always show the exponent sign, minExp = minimum exponent digits. */
    sci?: { plus: boolean; minExp: number };
    /** Second section of the format string (negative values). Absent: use the first section with a "-" sign. Empty: render empty text (lit is the empty string). */
    neg?: Fmt;
    /** Third section (zero values). Absent: use the first section. Empty: render empty text. */
    zero?: Fmt;
    /** Section with no 0 or # placeholder (e.g. "-" or "n/a"): shown verbatim instead of a number. */
    lit?: string;
}
export const DEFAULT_FMT: Fmt = { prefix: "", suffix: "", minDec: 0, maxDec: 2, pct: false, group: true, scale: 0 };

/** Splits a format string into sections (positive;negative;zero;text) on ";" that is outside quotes and not preceded by a backslash. */
function splitSections(format: string): string[] {
    const out: string[] = [];
    let cur = "", inQ = false, esc = false;
    for (const ch of format) {
        if (esc) { cur += ch; esc = false; continue; }
        if (ch === "\\") { cur += ch; esc = true; continue; }
        if (ch === "\"") { inQ = !inQ; cur += ch; continue; }
        if (ch === ";" && !inQ) { out.push(cur); cur = ""; continue; }
        cur += ch;
    }
    out.push(cur);
    return out;
}

/** Reads a bracket [..] at index i: [$X-th-TH] yields the text X (native output for the locale part is erratic and is not replicated); anything else, e.g. [Red], is shown literally (native does not strip it). Returns [text, closing index]. */
function bracket(sec: string, i: number): [string, number] {
    const j = sec.indexOf("]", i + 1);
    const end = j < 0 ? sec.length : j;
    const inner = sec.slice(i + 1, end);
    if (inner.charAt(0) === "$") { const dash = inner.indexOf("-"); return [dash < 0 ? inner.slice(1) : inner.slice(1, dash), end]; }
    return [sec.slice(i, j < 0 ? sec.length : j + 1), end];
}

/** Does the section contain a 0 or # digit placeholder outside quotes, \x escapes and [..] brackets? */
function hasPlaceholder(sec: string): boolean {
    for (let i = 0; i < sec.length; i++) {
        const ch = sec[i];
        if (ch === "\\") { i++; continue; }
        if (ch === "\"") { const j = sec.indexOf("\"", i + 1); if (j < 0) return false; i = j; continue; }
        if (ch === "[") { i = bracket(sec, i)[1]; continue; }
        if (ch === "0" || ch === "#") return true;
    }
    return false;
}

/** A section without digit placeholders is plain text: \x gives x, "..." gives the inner text, [..] follows the bracket rule, any other character is kept. */
function litText(sec: string): string {
    let t = "";
    for (let i = 0; i < sec.length; i++) {
        const ch = sec[i];
        if (ch === "\\") { if (i + 1 < sec.length) t += sec[i + 1]; i++; continue; }
        if (ch === "\"") { const j = sec.indexOf("\"", i + 1); const end = j < 0 ? sec.length : j; t += sec.slice(i + 1, end); i = end; continue; }
        if (ch === "[") { const b = bracket(sec, i); t += b[0]; i = b[1]; continue; }
        t += ch;
    }
    return t;
}

/** Parses one section that has digit placeholders into display options. */
function parseSection(sec: string): Fmt {
    let prefix = "", suffix = "", pat = "", pct = false, state = 0, sci: Fmt["sci"];
    for (let i = 0; i < sec.length; i++) {
        const ch = sec[i];
        let lit: string | null = null;
        if (ch === "\\") { lit = sec[i + 1] === undefined ? "" : sec[i + 1]; i++; }
        else if (ch === "\"") { const j = sec.indexOf("\"", i + 1); const end = j < 0 ? sec.length : j; lit = sec.slice(i + 1, end); i = end; }
        else if (ch === "[") { const b = bracket(sec, i); lit = b[0]; i = b[1]; }
        else if (ch === "%") { pct = true; lit = "%"; }   // printed where the format puts it ("0.00 %" -> 90.00 %, "% 0.00" -> % 90.00), as the native table does
        if (lit === null && state === 1 && (ch === "E" || ch === "e") && (sec[i + 1] === "+" || sec[i + 1] === "-") && sec[i + 2] === "0") {
            let j = i + 2, n = 0; while (sec[j] === "0") { j++; n++; }
            sci = { plus: sec[i + 1] === "+", minExp: n }; i = j - 1; state = 2; continue;
        }
        const isPat = lit === null && /[0#,.]/.test(ch);
        if (isPat && state < 2) { state = 1; pat += ch; continue; }
        if (state === 1) state = 2;
        const text = lit !== null ? lit : ch;
        if (state === 0) prefix += text; else suffix += text;
    }
    // Commas (native Power BI table, Service 13/12/2026): at the end of the integer part they divide by 1,000 each when the decimal point or the end of the section follows (#,0,  #,0,.00),
    // and are dropped without dividing when a literal follows (#,0,"K"); after the decimal digits they are printed as commas (#,0.0,"K" -> 1.5,K).
    let scale = 0, div = 0;
    const dot0 = pat.indexOf(".");
    if (dot0 >= 0) {
        let ip = pat.slice(0, dot0), fr = pat.slice(dot0 + 1), lit = 0;
        while (ip.endsWith(",")) { ip = ip.slice(0, -1); div++; }
        while (fr.endsWith(",")) { fr = fr.slice(0, -1); lit++; }
        if (lit) suffix = ",".repeat(lit) + suffix;
        pat = ip + "." + fr; scale = div;
    } else {
        while (pat.endsWith(",")) { pat = pat.slice(0, -1); scale++; }
        if (scale && suffix.replace("%", "") === "" && !sci) div = scale;   // a percent sign right after the commas still lets them divide
    }
    const group = pat.indexOf(",") >= 0;
    const dot = pat.indexOf(".");
    let minDec = 0, maxDec = 0;
    if (dot >= 0) { const d = pat.slice(dot + 1).replace(/,/g, ""); minDec = Math.min(20, (d.match(/0/g) || []).length); maxDec = Math.min(20, d.length); }   // older Intl engines accept at most 20 decimals (newer ones 100), so cap at 20 to never throw
    return { prefix, suffix, minDec, maxDec, pct, group, scale, div, sci };
}

/**
 * Parses a measure format string into display options: prefix, suffix, decimals, %, thousands separator.
 * scale = number of trailing commas after the integer digits; div (set by parseSection) is how many times the value is divided by 1,000, matching the native table.
 * Sections are separated by ";" as positive;negative;zero (the fourth, text section is unused), matching the native Power BI visual.
 * An empty section renders empty text (lit is ""); a section with no 0 or # is plain text (lit); a first section without a digit placeholder falls back to the defaults.
 */
export function parseFormat(format?: string | null): Fmt {
    if (!format || typeof format !== "string") return { ...DEFAULT_FMT };
    const secs = splitSections(format);
    if (!hasPlaceholder(secs[0])) return { ...DEFAULT_FMT };
    const out = parseSection(secs[0]);
    const other = (s: string | undefined): Fmt | undefined => (s === undefined ? undefined : s === "" ? { ...DEFAULT_FMT, lit: "" } : hasPlaceholder(s) ? parseSection(s) : { ...DEFAULT_FMT, lit: litText(s) });
    const neg = other(secs[1]), zero = other(secs[2]);
    if (neg) out.neg = neg;
    if (zero) out.zero = zero;
    return out;
}

/**
 * Picks the format section for value v from the sign of the raw value (not the rounded one, as native does):
 * zero uses the third section (absent: first); negative uses the second section, which carries its own sign (absent: first section with auto = true, so the caller adds "-"); positive uses the first.
 */
function pickSection(v: number, f: Fmt): { g: Fmt; auto: boolean } {
    if (v === 0) return { g: f.zero || f, auto: false };
    if (v < 0) return f.neg ? { g: f.neg, auto: false } : { g: f, auto: true };
    return { g: f, auto: false };
}

const NF = new Map<string, Intl.NumberFormat>();
/** Cached en-US number formatter (creating one per call is far slower when drawing thousands of labels). */
function digits(x: number, minDec: number, maxDec: number, group: boolean): string {
    const key = minDec + "|" + maxDec + "|" + (group ? 1 : 0);
    let f = NF.get(key);
    if (!f) { f = new Intl.NumberFormat("en-US", { minimumFractionDigits: minDec, maximumFractionDigits: maxDec, useGrouping: group }); NF.set(key, f); }
    return f.format(x);
}

/** Scientific text: one integer digit, the section's decimals, then E and the exponent (sign always with E+, only when negative with E-). */
function sciText(a: number, g: Fmt): string {
    let e = a > 0 && isFinite(a) ? Math.floor(Math.log10(a)) : 0, m = a === 0 ? 0 : a / Math.pow(10, e);
    if (m !== 0 && Number(m.toFixed(g.maxDec)) >= 10) { e++; m = a / Math.pow(10, e); }
    const sc = g.sci as NonNullable<Fmt["sci"]>, ex = String(Math.abs(e)).padStart(sc.minExp, "0");
    return digits(m, g.minDec, g.maxDec, false) + "E" + (e < 0 ? "-" : sc.plus ? "+" : "") + ex;
}

/** Full number text using the measure format (positive, negative and zero sections). shape adjusts the decimals of the chosen section (used when abbreviating). */
export function fmtNum(v: number, f: Fmt, shape?: (g: Fmt) => Fmt): string {
    const p = pickSection(v, f);
    if (p.g.lit !== undefined) return p.g.lit;
    const g = shape ? shape(p.g) : p.g;
    if (g.sci) return (p.auto && v !== 0 ? "-" : "") + g.prefix + sciText(Math.abs(g.pct ? v * 100 : v), g) + g.suffix;
    const s = digits(Math.abs(g.pct ? v * 100 : v) / (g.div ? Math.pow(1000, g.div) : 1), g.minDec, g.maxDec, g.group);
    const zero = Number(s.replace(/,/g, "")) === 0;
    return (p.auto && !zero ? "-" : "") + g.prefix + s + g.suffix;
}


const FMT_CACHE = new Map<string, Fmt>();
/** Memoized parseFormat (each format string is parsed once, not per cell). */
function fmtOf(format?: string | null): Fmt {
    if (!format) return DEFAULT_FMT;
    let f = FMT_CACHE.get(format);
    if (!f) { f = parseFormat(format); if (FMT_CACHE.size > 500) FMT_CACHE.clear(); FMT_CACHE.set(format, f); }
    return f;
}

/** Are two value arrays equal element by element? Dates compare by time, NaN equals NaN, the same array is trivially equal. Used to decide whether an update carries unchanged data; errs on the safe side (reports "different", which redraws). */
export function sameValues(a: ReadonlyArray<unknown>, b: ReadonlyArray<unknown>): boolean {
    if (a === b) return true;
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
        const x = a[i], y = b[i];
        if (x === y) continue;
        if (x instanceof Date && y instanceof Date) { if (x.getTime() === y.getTime() || (isNaN(x.getTime()) && isNaN(y.getTime()))) continue; return false; }
        if (typeof x === "number" && typeof y === "number" && isNaN(x) && isNaN(y)) continue;
        return false;
    }
    return true;
}

/** Description of one host data column: meta = all non-value text (queryName, format, expr kind, column colors); values and hl (highlights) as sent; rowObjs = per-row color rules (fx). */
export interface ColDesc { meta: string; values: ReadonlyArray<unknown>; hl?: ReadonlyArray<unknown>; rowObjs?: ReadonlyArray<unknown>; fm?: ReadonlyArray<unknown>; }
/** Are two rounds of data identical in everything that affects table drawing (values, highlights, per-row colors, and each column's meta)? */
export function sameColDescs(a: ReadonlyArray<ColDesc>, b: ReadonlyArray<ColDesc>): boolean {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
        const x = a[i], y = b[i];
        if (x.meta !== y.meta || !sameValues(x.values, y.values)) return false;
        if ((x.hl === undefined) !== (y.hl === undefined) || (x.hl && y.hl && !sameValues(x.hl, y.hl))) return false;
        if ((x.fm === undefined) !== (y.fm === undefined) || (x.fm && y.fm && !sameValues(x.fm, y.fm))) return false;   // dynamic format strings per row
        if ((x.rowObjs === undefined) !== (y.rowObjs === undefined)) return false;
        if (x.rowObjs && y.rowObjs && x.rowObjs !== y.rowObjs && JSON.stringify(x.rowObjs) !== JSON.stringify(y.rowObjs)) return false;
    }
    return true;
}

/** Cell display text. Dates use local time as dd/mm/yyyy (not UTC, to avoid the day shifting back); empty is "" (distinct from 0). */
/** Format string of row i: the row's dynamic format string (formats, from the host's format column) when there is one, else the column format. */
export function cellFormat(c: Pick<Col, "format" | "formats">, i: number): string | undefined {
    const f = c.formats ? c.formats[i] : null;
    return f ? f : c.format;
}
/** Format string of a locally computed total: the row format when every row shares one, else the column format, else the most common row format. */
export function totalFormat(c: Pick<Col, "format" | "formats">): string | undefined {
    const fs = c.formats; if (!fs || !fs.length) return c.format;
    const cnt = new Map<string, number>(); for (const f of fs) if (f) cnt.set(f, (cnt.get(f) || 0) + 1);
    if (cnt.size === 1) return [...cnt.keys()][0];
    if (c.format) return c.format;
    let best: string | undefined, bn = 0; for (const [f, k] of cnt) if (k > bn) { best = f; bn = k; }
    return best;
}

/** Custom date and time formats as the native table shows them (Service, en-US): dd mmm yyyy -> 03 Jan 2024, hh:nn:ss AM/PM -> 02:05:09 PM, yyyy-MM-dd -> 2024-01-03.
 *  m and mm are minutes right after an hour or before seconds, otherwise the month; M is always the month. Hours use a 12-hour clock only when AM/PM (or A/P, tt) is present.
 *  Named formats (Short Date, Long Date, General Date) follow the report locale and are not replicated: null is returned and the default text is used. */
type DTok = { k: "lit"; t: string } | { k: "y" | "M" | "d" | "h" | "n" | "s"; n: number } | { k: "ap"; t: string };
const DT_CACHE = new Map<string, DTok[] | null>();
const MON_EN = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAY_EN = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
let MON = MON_EN, MON3 = MON_EN.map(x => x.slice(0, 3)), DAY = DAY_EN, DAY3 = DAY_EN.map(x => x.slice(0, 3));
/** Month and weekday names follow the Power BI language, as the native table does (Desktop in Thai shows dd mmm yyyy as 03 ม.ค. 2024). English names are kept when the language is English or unknown. */
export function setDateLocale(loc: string | undefined): void {
    MON = MON_EN; MON3 = MON_EN.map(x => x.slice(0, 3)); DAY = DAY_EN; DAY3 = DAY_EN.map(x => x.slice(0, 3));
    if (!loc || /^en\b/i.test(loc)) return;
    try {
        const f = (o: Intl.DateTimeFormatOptions) => { const d = new Intl.DateTimeFormat(loc, Object.assign({ timeZone: "UTC" }, o)); return (t: number) => d.format(t); };
        const ml = f({ month: "long" }), ms = f({ month: "short" }), wl = f({ weekday: "long" }), ws = f({ weekday: "short" });
        const mon = Array.from({ length: 12 }, (_, m) => Date.UTC(2024, m, 15)), day = Array.from({ length: 7 }, (_, w) => Date.UTC(2024, 0, 7 + w));   // 07/01/2024 is a Sunday
        MON = mon.map(ml); MON3 = mon.map(ms); DAY = day.map(wl); DAY3 = day.map(ws);
    } catch { /* keep English */ }
    DT_CACHE.clear();
}
function dateToks(f: string): DTok[] | null {
    const hit = DT_CACHE.get(f); if (hit !== undefined) return hit;
    let out: DTok[] | null = [];
    if (/^\s*(general|long|medium|short)\s+(date|time)\s*$/i.test(f)) out = null;
    for (let i = 0; out && i < f.length;) {
        const ch = f[i], lo = ch.toLowerCase();
        if (ch === "%" && /[A-Za-z]/.test(f[i + 1] ?? "")) { i++; continue; }   // .NET marks a lone specifier with % ("dddd, %d MMMM yyyy"): the % itself is not printed
        if (ch === "\\") { out.push({ k: "lit", t: f[i + 1] ?? "" }); i += 2; continue; }
        if (ch === "\"") { const j = f.indexOf("\"", i + 1), e = j < 0 ? f.length : j; out.push({ k: "lit", t: f.slice(i + 1, e) }); i = e + 1; continue; }
        const ap = /^(AM\/PM|am\/pm|A\/P|a\/p|tt)/.exec(f.slice(i)); if (ap) { out.push({ k: "ap", t: ap[1] }); i += ap[1].length; continue; }
        if (ch === "0" || ch === "#") { out = null; break; }   // a number format on a date value: keep the default text
        if ("ydhns".includes(lo) || ch === "m" || ch === "M") {
            let j = i; while (f[j] === ch || (lo !== "m" && f[j]?.toLowerCase() === lo)) j++;
            const n = j - i, k = ch === "M" ? "M" : lo === "m" ? "m" : lo === "y" ? "y" : lo === "d" ? "d" : lo === "h" ? "h" : lo === "n" ? "n" : "s";
            out.push(k === "m" ? { k: "M", n: -n } : { k: k as "y" | "d" | "h" | "n" | "s", n }); i = j; continue;
        }
        if (/[A-Za-z]/.test(ch)) { out = null; break; }   // a letter that is not a date token (General, G, T ...): not a custom date format, keep the default text
        out.push({ k: "lit", t: ch }); i++;
    }
    if (out && /^\s*[A-Za-z]\s*$/.test(f)) out = null;   // one letter alone is a standard format name (d, D, g, G), not a pattern
    if (out) {
        const real = out.filter(t => t.k !== "lit");
        if (!real.length) out = null;
        else for (let x = 0; x < real.length; x++) {   // lowercase m (n < 0): minutes after an hour or before seconds when it is one or two letters long
            const t = real[x] as { k: string; n: number }; if (t.k !== "M" || t.n >= 0) continue;
            const n = -t.n, prev = real[x - 1] as { k: string } | undefined, next = real[x + 1] as { k: string } | undefined;
            if (n <= 2 && (prev?.k === "h" || next?.k === "s")) { t.k = "n"; t.n = n; } else t.n = n;
        }
    }
    if (DT_CACHE.size > 200) DT_CACHE.clear();
    DT_CACHE.set(f, out); return out;
}
function dateText(v: Date, f: string): string | null {
    if (isNaN(v.getTime())) return "";
    const toks = dateToks(f); if (!toks) return null;
    const ampm = toks.some(t => t.k === "ap"), H = v.getHours();
    let s = "";
    for (const t of toks) {
        if (t.k === "lit") { s += t.t; continue; }
        if (t.k === "ap") { const pm = H >= 12, u = t.t[0] === "A" || t.t === "tt"; s += t.t.length === 3 ? (pm ? "P" : "A") : (u ? (pm ? "PM" : "AM") : (pm ? "pm" : "am")); continue; }
        const n = t.n;
        if (t.k === "y") s += n <= 2 ? pad(v.getFullYear() % 100) : String(v.getFullYear());
        else if (t.k === "M") { const m = v.getMonth(); s += n >= 4 ? MON[m] : n === 3 ? MON3[m] : n === 2 ? pad(m + 1) : String(m + 1); }
        else if (t.k === "d") { const d = v.getDate(), w = v.getDay(); s += n >= 4 ? DAY[w] : n === 3 ? DAY3[w] : n === 2 ? pad(d) : String(d); }
        else if (t.k === "h") { const h = ampm ? (H % 12 || 12) : H; s += n >= 2 ? pad(h) : String(h); }
        else if (t.k === "n") s += n >= 2 ? pad(v.getMinutes()) : String(v.getMinutes());
        else s += n >= 2 ? pad(v.getSeconds()) : String(v.getSeconds());
    }
    return s;
}

export function fmt(v: Prim, format?: string): string {
    if (v === null || v === undefined) return "";
    if (typeof v === "number" && isNaN(v)) return "NaN";   // defensive in case the host changes: Desktop currently sends NaN and Infinity of a measure as null. Microsoft's table shows NaN/Infinity, but this visual can only show empty
    if (v instanceof Date && format) { const dt = dateText(v, format); if (dt !== null) return dt; }
    if (v instanceof Date) { if (isNaN(v.getTime())) return ""; const t = tod(v); return `${pad(v.getDate())}/${pad(v.getMonth() + 1)}/${v.getFullYear()}` + (t ? ` ${pad(v.getHours())}:${pad(v.getMinutes())}` + (v.getSeconds() ? `:${pad(v.getSeconds())}` : "") : ""); }   // with a time part, show the time too (rows on different times must be distinguishable)
    if (typeof v === "number") return fmtNum(v, fmtOf(format));   // picks the positive;negative;zero section by the sign of the raw value, plus prefix and suffix (native behavior)
    if (typeof v === "boolean") return v ? LBL.yes : LBL.no;
    return String(v);
}

/** Date columns: Desktop sends them as ISO UTC text, e.g. local midnight of 09/04/2025 in Thailand (UTC+7) arrives as "2025-04-08T17:00:00.000Z".
 *  Parse it as a real instant first, then let fmt use local time. Never slice the text to 10 characters (that gives the previous day). */
export function asDate(v: Prim): Prim {
    if (typeof v === "string" && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(v)) { const d = new Date(v); return isNaN(d.getTime()) ? v : d; }
    return v;
}

/** Comparison key for values in the tick filter (dates by local date plus time of day; empty is "\u0000"). */
export function key(v: Prim): string {
    if (v === null || v === undefined || v === "" || (v instanceof Date && isNaN(v.getTime()))) return "\u0000";
    // the same day at different times counts as different values (DAX DISTINCT counts 08:00, 13:45 and midnight as 3 values); date-only values keep the original key so old bookmarks still work
    if (v instanceof Date) { const t = tod(v); return `d${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}` + (t ? "T" + t : ""); }
    return typeof v + ":" + String(v);
}

/** Tick filter in "exclude these values" mode: a set containing NOT_KEY passes every value that is not in the set (start from select-all, then untick; used when the data is incomplete).
 *  Without NOT_KEY the set passes only its members (the original mode). Every tick-filter check must go through passKey. */
export const NOT_KEY = "\u0001not";
export function passKey(set: ReadonlySet<string>, k: string): boolean { return set.has(NOT_KEY) ? !set.has(k) : set.has(k); }
/** Inverse of key(): the raw value for a ticked key that is not among the currently loaded rows; undefined if the key cannot be decoded. */
export function rawOfKey(k: string): Prim | undefined {
    if (k === "\u0000") return null;
    if (k.startsWith("string:")) return k.slice(7);
    if (k.startsWith("number:")) { const x = Number(k.slice(7)); return isFinite(x) ? x : undefined; }
    if (k === "boolean:true") return true; if (k === "boolean:false") return false;
    const m = /^d(\d{4})-(\d{2})-(\d{2})(?:T(\d+))?$/.exec(k);
    if (m) { const t = Number(m[4] || 0);   // wall-clock time of day: build from its parts (adding elapsed ms to midnight is an hour off on DST change days)
        return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Math.floor(t / 3600000), Math.floor(t / 60000) % 60, Math.floor(t / 1000) % 60, t % 1000); }
    return undefined;
}
/** A text value pasted into the menu with different case than the data (k001 vs K001): once the real values load, swap the key for the real value's key (the model compares case-insensitively). Returns true if anything changed. */
export function remapCase(set: Set<string>, u: ReadonlyArray<Prim>): boolean {
    const miss = new Map<string, string>();   // pasted text -> its key, kept only while no value matches it exactly
    for (const k of set) if (k.startsWith("string:")) miss.set(k.slice(7), k);
    if (!miss.size) return false;
    for (const x of u) if (typeof x === "string" && miss.delete(x) && !miss.size) return false;   // exact matches stay as they are; this pass does no lowercasing
    const want = new Map<string, string[]>();   // lowercased pasted text -> keys still waiting for a value with that text
    for (const [t, k] of miss) { const l = t.toLowerCase(), a = want.get(l); if (a) a.push(k); else want.set(l, [k]); }
    let ch = false;
    for (const x of u) {
        if (typeof x !== "string") continue;
        const l = x.toLowerCase(), ks = want.get(l); if (!ks) continue;
        const r = "string:" + x; for (const k of ks) { set.delete(k); set.add(r); } ch = true;   // the first value in data order wins, as before
        want.delete(l); if (!want.size) break;
    }
    return ch;
}

/** Label for empty values; the visual overrides it from its localization strings (e.g. "(Blank)" in English). */
export const LBL = { blank: "(Blank)", yes: "True", no: "False" };
export interface Distinct { key: string; label: string; count: number; sum: number | null; raw: Prim; fl?: string; }
/** Distinct values of column c within rows, with row counts and, when a measure column is given, its total per value; sorted by label (Thai collation), empty last. */
export function distinct(cols: Col[], c: number, rows: number[], measure = -1): Distinct[] {
    const m = new Map<string, Distinct>(), acc = new Map<string, Acc>();
    for (const i of rows) {
        const v = cols[c].values[i], k = key(v);
        let d = m.get(k);
        if (!d) { d = { key: k, label: k === "\u0000" ? LBL.blank : fmt(v, cols[c].format), count: 0, sum: measure >= 0 ? 0 : null, raw: v }; m.set(k, d); }
        d.count++;
        if (measure >= 0) { const x = cols[measure].values[i]; if (typeof x === "number" && !isNaN(x)) { let a = acc.get(k); if (!a) acc.set(k, a = new Acc()); a.add(x); d.sum = a.v; } }
    }
    return [...m.values()].sort((a, b) => (a.key === "\u0000" ? 1 : b.key === "\u0000" ? -1 : cmp(a.raw, b.raw)));
}

/** One shared Thai collator. Every pair gives the same result as a.localeCompare(b, "th") (verified on thousands of pairs) but a collator is not re-created per call, about 3x faster at 110k values. */
const COLLATOR = new Intl.Collator("th");

/**
 * Comparator for pure ASCII text (digits, English letters, hyphen) that matches Intl.Collator("th") on every pair (checked on millions of random pairs in node and Chromium) but is several times faster because it avoids ICU.
 * Observed behavior: the Thai collator ignores hyphens at every level (R21-12 equals R2112, W- equals W).
 * Level 1: compare primary weights one non-hyphen character at a time (digits before letters, case-insensitive); the string that does not run out first is greater. Level 3: compare case position by position (lowercase first); all equal gives 0.
 * Only valid when every value in the column matches SIMPLE_ASCII (ranks checks this before use; otherwise the Collator is used).
 */
export const SIMPLE_ASCII = /^[0-9A-Za-z-]+$/;
const PW = new Uint8Array(128);
{ for (let c = 48; c <= 57; c++) PW[c] = c - 48 + 2; for (let c = 97; c <= 122; c++) PW[c] = c - 97 + 12; for (let c = 65; c <= 90; c++) PW[c] = c - 65 + 12; }
export function simpleCmp(a: string, b: string): number {
    const la = a.length, lb = b.length;
    let i = 0, j = 0;
    for (;;) {
        while (i < la && a.charCodeAt(i) === 45) i++;
        while (j < lb && b.charCodeAt(j) === 45) j++;
        if (i >= la || j >= lb) break;
        const x = PW[a.charCodeAt(i)], y = PW[b.charCodeAt(j)];
        if (x !== y) return x < y ? -1 : 1;
        i++; j++;
    }
    if (i < la) return 1;
    if (j < lb) return -1;
    i = 0; j = 0;
    for (;;) {
        while (i < la && a.charCodeAt(i) === 45) i++;
        while (j < lb && b.charCodeAt(j) === 45) j++;
        if (i >= la) break;
        const x = a.charCodeAt(i), y = b.charCodeAt(j);
        if (x !== y) return x > y ? -1 : 1;   // lowercase (higher char code than uppercase) comes first
        i++; j++;
    }
    return 0;   // only hyphens differ: equal (the Collator also gives 0, e.g. W- vs W)
}

/**
 * Startup self-check: the WebView2 in Desktop may ship a different ICU than the environments where simpleCmp was verified (node and Chromium), so simpleCmp is compared with Intl.Collator("th") on a deterministic set of hard pairs
 * (hyphens in various positions, upper/lower case, digits vs letters, different lengths, hyphen-only strings). It runs once per instance (the result is cached). A single mismatch disables the fast path (ColIx.simple is false) and the Collator is used everywhere.
 */
function hardPairs(): Array<[string, string]> {
    const T = ["a", "A", "b", "B", "z", "Z", "0", "1", "9", "-", "--", "a-", "-a", "A-", "-A", "a-b", "A-B", "a-B", "ab", "aB", "Ab", "AB", "a1", "A1", "a-1", "a1-", "1a", "1-a", "0-", "-0", "R2", "R21", "R21-1", "R21-10", "R21-9", "R21-100", "R21100", "r21-1", "r21-10", "x-y-z", "xyz", "XYZ", "x--y", "9-9", "99", "a0", "A0", "0a", "0A"];
    const out: Array<[string, string]> = [];
    for (let i = 0; i < T.length; i++) for (let j = i + 1; j < T.length; j += 3) out.push([T[i], T[j]]);   // about 400 pairs (j advances in steps of 3)
    let seed = 20261209; const rnd = () => (seed = (seed * 1664525 + 1013904223) >>> 0) / 4294967296;
    const al = "0123456789abcdefABCDEF-";
    for (let k = 0; k < 120; k++) { const mk = () => { let x = ""; const l = 1 + Math.floor(rnd() * 6); for (let q = 0; q < l; q++) x += al[Math.floor(rnd() * al.length)]; return x; }; out.push([mk(), mk()]); }
    return out;
}
export const SIMPLE_CHECK_PAIRS: Array<[string, string]> = hardPairs().filter(([a, b]) => SIMPLE_ASCII.test(a) && SIMPLE_ASCII.test(b)).slice(0, 220);
let simpleTrust: boolean | null = null;
export function simpleCmpTrusted(): boolean {
    if (simpleTrust === null) { simpleTrust = true; for (const [a, b] of SIMPLE_CHECK_PAIRS) if (Math.sign(simpleCmp(a, b)) !== Math.sign(COLLATOR.compare(a, b))) { simpleTrust = false; break; } }
    return simpleTrust;
}

/** Compares values for sorting: empty always last, numbers and dates by value, text with the Thai collator. */
export function cmp(a: Prim, b: Prim): number {
    if (typeof a === "string" && typeof b === "string" && a !== "" && b !== "") return COLLATOR.compare(a, b);   // fast path for the most common case (both non-empty text), same result as the full path below
    const ea = isEmpty(a), eb = isEmpty(b);
    if (ea || eb) return ea === eb ? 0 : ea ? 1 : -1;
    if (a instanceof Date && b instanceof Date) return a.getTime() - b.getTime();
    if (typeof a === "number" && typeof b === "number") return a - b;
    return COLLATOR.compare(String(a), String(b));
}

/**
 * Normalizes text before comparison (for building search keys only; never use it on displayed labels or on values sent elsewhere):
 * strips invisible characters (ZWSP, ZWNJ, ZWJ, WJ, BOM); applies NFKC (a decomposed sara am from PDFs becomes the single precomposed character, full-width becomes half-width);
 * swaps tone mark and nikhahit so nikhahit comes first (the two spellings of a word like "water" get one key; NFKC alone is not enough); collapses repeated whitespace; trims; lowercases when ignoreCase is set.
 */
const FOLD_ASCII = /^(?:[\x21-\x7E]+(?: [\x21-\x7E]+)*)?$/;
export function foldText(s: string, ignoreCase: boolean = true): string {
    const t = String(s);
    // ASCII fast path for text without leading/trailing spaces, repeated spaces or control characters: every step below would leave it unchanged (verified identical on random inputs)
    if (FOLD_ASCII.test(t)) return ignoreCase ? t.toLowerCase() : t;
    const n = t
        .replace(/[\u200B-\u200D\u2060\uFEFF]/g, "")
        .normalize("NFKC")
        .replace(/([\u0E48-\u0E4B])\u0E4D/g, "\u0E4D$1")
        .replace(/\s+/g, " ")
        .trim();
    return ignoreCase ? n.toLowerCase() : n;
}

export interface Sort { col: number; dir: 1 | -1; }
/** cs = per-column search boxes: column -> typed text; each filters its own column only, all boxes are ANDed (absent = no filter). */
/** orders = custom sort order per column: value keys (key()) in the order the author picked; listed values sort in that order, unlisted ones after them, empty last. */
export interface View { filters: Map<number, Set<string>>; search: string; sorts: Sort[]; cs?: Map<number, string>; color?: { f?: ColorPick; s?: ColorPick }; orders?: Map<number, string[]>; }
/** The color picked to filter by (f) or to sort first (s) for column k; color "" = no color; font = text color instead of fill. */
export interface ColorPick { k: string; color: string; font: boolean }

// ---------------------------------------------------------------- Per-column search boxes
/**
 * Converts the text in a column search box into a condition:
 *  numeric column: >=, <=, >, <, = followed by a number (commas allowed), or a range a..b (inclusive);
 *  date column: the same with dd/mm/yyyy (compares whole days in local time; a range includes the whole last day);
 *  otherwise: the displayed text contains the term (folded with foldText, case-insensitive); empty text gives null.
 *  Text mode also accepts =term (matches the whole value) and term* (starts with), both case-insensitive. These push down to the model as cheap filters: on a 100M-row DirectQuery source equality and starts-with run in well under a second while Contains takes tens of seconds.
 */
export type ColCond =
    | { kind: "text"; q: string; raw: string; mode?: "eq" | "pre" }
    | { kind: "num"; lo: number | null; loInc: boolean; hi: number | null; hiInc: boolean }
    | { kind: "date"; lo: number | null; hi: number | null };   // local-time ms; lo inclusive, hi exclusive
export type ColKind = "num" | "date" | "text";
/** Column kind from the non-empty values: all numbers = num, all dates = date, anything else (or all empty) = text.
 *  Scans the whole column once per values array (cached by the array); with limit, looks only at the first limit values and does not cache (used for sample text in the box, not to decide filtering).
 *  Without the cache, rescanning on every header build slowed sort clicks at a million rows. */
const KIND_CACHE = new WeakMap<object, ColKind>();
// When there is no non-empty value to inspect (0 rows, or a column that is empty in the returned rows), fall back to the kind Power BI declares (c.kind).
//   Otherwise after a 0-row result a rule like "<100" on a numeric column would be treated as text and sent to the model as Contains "<100".
export function colKindOf(c: { values: ArrayLike<Prim>; kind?: ColKind }, limit?: number): ColKind {
    const vs = c.values, full = limit === undefined || limit >= vs.length;
    if (full) { const hit = KIND_CACHE.get(vs as object); if (hit) return hit; }
    let num = 0, date = 0, other = 0; const end = full ? vs.length : (limit as number);
    for (let i = 0; i < end; i++) { const v = vs[i]; if (v === null || v === undefined || v === "") continue; if (typeof v === "number") num++; else if (v instanceof Date) date++; else { other++; break; } }
    const k: ColKind = other || (num && date) ? "text" : num ? "num" : date ? "date" : (c.kind || "text");
    if (full) KIND_CACHE.set(vs as object, k);
    return k;
}
const CS_OP = /^(>=|<=|>|<|=)\s*(.+)$/, CS_RANGE = /^(.+?)\s*\.\.\s*(.+)$/;
function csNum(t: string): number | null { const x = t.replace(/[,\s]/g, ""); return /^-?\d+(\.\d+)?$/.test(x) ? Number(x) : null; }
function csDay(t: string): number | null {
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t.trim()); if (!m) return null;
    const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    return d.getDate() === Number(m[1]) && d.getMonth() === Number(m[2]) - 1 ? d.getTime() : null;
}
function nextDay(ms: number): number { const d = new Date(ms); return new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1).getTime(); }
export function parseColSearch(text: string, kind: ColKind): ColCond | null {
    const raw = String(text ?? "").trim(); if (!raw) return null;
    const text0 = (): ColCond => {
        const m = /^=\s*(.+)$/.exec(raw), p = !m && raw.length > 1 && raw.indexOf("*") === raw.length - 1 ? raw.slice(0, -1).trim() : "", r = m ? m[1].trim() : p || raw;
        return m ? { kind: "text", q: foldText(r, true), raw: r, mode: "eq" } : p ? { kind: "text", q: foldText(r, true), raw: r, mode: "pre" } : { kind: "text", q: foldText(r, true), raw: r };
    };
    if (kind === "text") return text0();
    const val = kind === "num" ? csNum : csDay, r = CS_RANGE.exec(raw), o = r ? null : CS_OP.exec(raw);
    let lo: number | null = null, hi: number | null = null, loInc = true, hiInc = true;
    if (r) { lo = val(r[1]); hi = val(r[2]); if (lo === null || hi === null) return text0(); }
    else if (o) {
        const x = val(o[2]); if (x === null) return text0();
        if (o[1] === "=") { lo = x; hi = x; } else if (o[1][0] === ">") { lo = x; loInc = o[1] === ">="; } else { hi = x; hiInc = o[1] === "<="; }
    }
    // date column: a bare full date means that whole day (same rows as a dd/mm/yyyy text search, but it can be sent to the model as a filter)
    else if (kind === "date" && csDay(raw) !== null) { lo = csDay(raw); hi = lo; }
    else return text0();
    if (kind === "num") return { kind: "num", lo, loInc, hi, hiInc };
    // date: convert to a half-open range [lo, hi) by day
    return { kind: "date", lo: lo === null ? null : loInc ? lo : nextDay(lo), hi: hi === null ? null : hiInc ? nextDay(hi) : hi };
}
// The configured row cap (toolbar.loadCap) is a maximum that must not be exceeded: request the next chunk only if the total stays within the cap.
//   The old check (nHave >= cap) at 149,996 of a 150,000 cap still requested another chunk and loaded 179,995 rows while the label said 150,000.
//   chunk = size of the first chunk of the set (the host sends 30,000, then 29,999); an unknown chunk (0) falls back to the old rule.
export function capReached(nHave: number, cap: number, chunk: number): boolean { return cap > 0 && (nHave >= cap || (chunk > 0 && nHave + chunk > cap)); }
/** Does the folded text satisfy the text condition (contains, whole value, or starts with)? */
export function textHit(f: string, cond: { q: string; mode?: "eq" | "pre" }): boolean { return cond.mode === "eq" ? f === cond.q : cond.mode === "pre" ? f.startsWith(cond.q) : f.includes(cond.q); }
/** Distinct values (per idx.colIx(c).u) that satisfy the condition = 1. */
export function colCondOk(cols: Col[], c: number, cond: ColCond, idx: SearchIndex): Uint8Array {
    const u = idx.colIx(c).u, ok = new Uint8Array(u.length);
    if (cond.kind === "text") { const fu = idx.foldU(c); for (let k = 0; k < u.length; k++) if (textHit(fu[k], cond)) ok[k] = 1; return ok; }
    for (let k = 0; k < u.length; k++) {
        const v = u[k]; let x: number;
        if (cond.kind === "num") { if (typeof v !== "number" || isNaN(v)) continue; x = v; } else { if (!(v instanceof Date) || isNaN(v.getTime())) continue; x = v.getTime(); }
        if (cond.kind === "num") { if (cond.lo !== null && (cond.loInc ? x < cond.lo : x <= cond.lo)) continue; if (cond.hi !== null && (cond.hiInc ? x > cond.hi : x >= cond.hi)) continue; }
        else { if (cond.lo !== null && x < cond.lo) continue; if (cond.hi !== null && x >= cond.hi) continue; }
        ok[k] = 1;
    }
    return ok;
}
/** Conditions of every search box that has text. */
export function colConds(cols: Col[], v: View): { c: number; cond: ColCond }[] {
    const out: { c: number; cond: ColCond }[] = [];
    if (v.cs) for (const [c, t] of v.cs) { if (c >= cols.length) continue; const cond = parseColSearch(t, colKindOf(cols[c])); if (cond) out.push({ c, cond }); }
    return out.sort((a, b) => a.c - b.c);
}

// ---------------------------------------------------------------- Color rules evaluated by the visual itself
/**
 * Format > Conditional formatting > Color rules: "<column name>: <condition> [text] <color>", rules separated by ";" or a new line.
 *  Condition = same language as the search box under the column header (>=1 <2, 1..5, <=31/12/2022, a word in a text column); several terms separated by spaces are ANDed; no condition = every row.
 *  "text" (or "font") before the color = text color, otherwise fill color; color = #rgb, #rrggbb or a name from COLOR_NAMES; the first matching rule wins.
 *  Why: the fx button cannot be used in table-mapping mode (the host does not send per-row rule results).
 */
export interface ColorRule { c: number; conds: ColCond[]; color: string; font: boolean; raw?: string[]; scale?: string[]; tot?: boolean; src?: number }   // src = color column: each row takes the color written in that column (like the fx Field value style)   // scale = 2 or 3 colors (low, [middle,] high) colored by value like the fx gradient   // raw = condition text as typed (used to convert a color filter into a column search box)
const COLOR_NAMES: Record<string, string> = {
    green: "#1AAB40", red: "#D64550", orange: "#E66C37", yellow: "#F2C80F", blue: "#118DFF", gray: "#A0A0A0", grey: "#A0A0A0", purple: "#744EC2",
    "เขียว": "#1AAB40", "แดง": "#D64550", "ส้ม": "#E66C37", "เหลือง": "#F2C80F", "ฟ้า": "#118DFF", "น้ำเงิน": "#118DFF", "เทา": "#A0A0A0", "ม่วง": "#744EC2",
};
const FONT_WORDS = new Set(["text", "font", "ตัวอักษร"]);
/** Word before the color that also colors the total row (like Apply to: Values and totals). */
const TOT_WORDS = new Set(["totals", "total", "รวม"]);
/** First word of a color scale rule: "<column>: scale [text] <low> [<middle>] <high>". */
const SCALE_WORDS = new Set(["scale", "gradient", "ไล่สี"]);
/** The 148 CSS named colors (a plain word such as "New" is not a color). */
const CSS_NAMES = new Set("aliceblue antiquewhite aqua aquamarine azure beige bisque black blanchedalmond blue blueviolet brown burlywood cadetblue chartreuse chocolate coral cornflowerblue cornsilk crimson cyan darkblue darkcyan darkgoldenrod darkgray darkgreen darkgrey darkkhaki darkmagenta darkolivegreen darkorange darkorchid darkred darksalmon darkseagreen darkslateblue darkslategray darkslategrey darkturquoise darkviolet deeppink deepskyblue dimgray dimgrey dodgerblue firebrick floralwhite forestgreen fuchsia gainsboro ghostwhite gold goldenrod gray green greenyellow grey honeydew hotpink indianred indigo ivory khaki lavender lavenderblush lawngreen lemonchiffon lightblue lightcoral lightcyan lightgoldenrodyellow lightgray lightgreen lightgrey lightpink lightsalmon lightseagreen lightskyblue lightslategray lightslategrey lightsteelblue lightyellow lime limegreen linen magenta maroon mediumaquamarine mediumblue mediumorchid mediumpurple mediumseagreen mediumslateblue mediumspringgreen mediumturquoise mediumvioletred midnightblue mintcream mistyrose moccasin navajowhite navy oldlace olive olivedrab orange orangered orchid palegoldenrod palegreen paleturquoise palevioletred papayawhip peachpuff peru pink plum powderblue purple rebeccapurple red rosybrown royalblue saddlebrown salmon sandybrown seagreen seashell sienna silver skyblue slateblue slategray slategrey snow springgreen steelblue tan teal thistle tomato turquoise violet wheat white whitesmoke yellow yellowgreen".split(" "));
/** Word that takes each row's color from another column: "<column>: [text] from <color column>". */
const FROM_WORDS = new Set(["from", "สีจาก"]);
/** A value from a color column as a CSS color: #rgb (expanded to #RRGGBB), #rrggbb or #rrggbbaa (upper case), a Thai name from COLOR_NAMES, a CSS color name (lower case), or rgb()/rgba(); anything else = "" (no color). */
export function fieldColor(v: Prim): string {
    if (typeof v !== "string") return "";
    const x = v.trim(); if (!x) return "";
    if (/^#[0-9a-f]{3}$/i.test(x)) return ("#" + x[1] + x[1] + x[2] + x[2] + x[3] + x[3]).toUpperCase();   // expanded so contrast and theme helpers (6-digit only) can read it
    if (/^#([0-9a-f]{6}|[0-9a-f]{8})$/i.test(x)) return x.toUpperCase();
    if (Object.prototype.hasOwnProperty.call(COLOR_NAMES, x) && /[^\x00-\x7f]/.test(x)) return COLOR_NAMES[x];
    if (CSS_NAMES.has(x.toLowerCase())) return x.toLowerCase();
    if (/^rgba?\(\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*\d{1,3}\s*(,\s*(0|1|0?\.\d+)\s*)?\)$/i.test(x)) return x.replace(/\s+/g, "");
    return "";
}
/** True when every non-empty value is a color and there is at least one (the column can be offered as a color source). */
export function looksLikeColors(vs: ArrayLike<Prim>): boolean {
    let any = false;
    for (let i = 0; i < vs.length; i++) { const v = vs[i]; if (v === null || v === undefined || v === "") continue; if (!fieldColor(v)) return false; any = true; }
    return any;
}
/** Columns used as color sources by the rules (they are not shown as table columns, like a field used only for formatting). */
export function colorSources(rules: ReadonlyArray<ColorRule>): number[] { return [...new Set(rules.filter(r => r.src !== undefined).map(r => r.src as number))].sort((a, b) => a - b); }
/** A color word of a rule as #RRGGBB: #rgb is expanded (the scale math and the contrast helpers read six digits), names come from COLOR_NAMES only (own keys, so "constructor" is not a color). */
function colorOfToken(t: string): string {
    const x = t.trim();
    if (/^#[0-9a-f]{3}$/i.test(x)) return ("#" + x[1] + x[1] + x[2] + x[2] + x[3] + x[3]).toUpperCase();
    if (/^#[0-9a-f]{6}$/i.test(x)) return x.toUpperCase();
    const k = x.toLowerCase(); return Object.prototype.hasOwnProperty.call(COLOR_NAMES, k) ? COLOR_NAMES[k] : "";
}
export function parseColorRules(text: string, cols: ReadonlyArray<{ name: string; values: ArrayLike<Prim>; kind?: ColKind }>): { rules: ColorRule[]; bad: string[] } {
    const rules: ColorRule[] = [], bad: string[] = [];
    for (const part0 of String(text ?? "").split(/[;\n]/)) {
        const part = part0.trim(); if (!part) continue;
        const ix = part.indexOf(":"); if (ix <= 0) { bad.push(part); continue; }
        const name = part.slice(0, ix).trim().toLowerCase(), c = cols.findIndex(x => String(x.name).trim().toLowerCase() === name);
        const toks = part.slice(ix + 1).replace(/(>=|<=|>|<|=)\s+/g, "$1").trim().split(/\s+/).filter(Boolean);
        const fi = toks.findIndex(w => FROM_WORDS.has(w.toLowerCase()));
        if (fi >= 0 && fi <= 2) {   // Color from a field: optional "text" before "from"; "totals" is refused (a color measure gives no value for the total row).
            const pre = toks.slice(0, fi).map(w => w.toLowerCase()), font = pre.some(w => FONT_WORDS.has(w)), sn = toks.slice(fi + 1).join(" ").toLowerCase();
            const src = sn ? cols.findIndex(x => String(x.name).trim().toLowerCase() === sn) : -1;
            if (c >= 0 && src >= 0 && src !== c && !pre.some(w => !FONT_WORDS.has(w))) { rules.push({ c, conds: [], color: "", font, src }); continue; }
            // Not a column after "from": read the part as an ordinary rule, so a text condition on the word "from" (e.g. "Status: from red") keeps working.
        }
        if (toks.length && SCALE_WORDS.has(toks[0].toLowerCase())) {   // Color scale: numeric columns only, 2 or 3 known colors.
            const rest = toks.slice(1), font = rest.length > 0 && FONT_WORDS.has(rest[0].toLowerCase()); if (font) rest.shift();
            const cs = rest.map(colorOfToken);
            if (c < 0 || colKindOf(cols[c]) !== "num" || cs.length < 2 || cs.length > 3 || cs.some(x => !x)) { bad.push(part); continue; }
            rules.push({ c, conds: [], color: cs[cs.length - 1], font, scale: cs }); continue;
        }
        const color = toks.length ? colorOfToken(toks[toks.length - 1]) : "";
        if (c < 0 || !color) { bad.push(part); continue; }
        toks.pop();
        let font = false, tot = false;   // "text" and "totals" right before the color, in either order
        for (let k = 0; k < 2 && toks.length; k++) { const w = toks[toks.length - 1].toLowerCase(); if (!font && FONT_WORDS.has(w)) { font = true; toks.pop(); } else if (!tot && TOT_WORDS.has(w)) { tot = true; toks.pop(); } }
        const kind = colKindOf(cols[c]); let ok = true; const conds: ColCond[] = [];
        if (kind === "text") { if (toks.length) { const q = parseColSearch(toks.join(" "), "text"); if (q) conds.push(q); } }
        else for (const t of toks) { const q = parseColSearch(t, kind); if (!q || q.kind !== kind) { ok = false; break; } conds.push(q); }
        if (!ok) { bad.push(part); continue; }
        const rule: ColorRule = { c, conds, color, font, raw: kind === "text" ? (toks.length ? [toks.join(" ")] : []) : toks.slice() }; if (tot) rule.tot = true;
        rules.push(rule);
    }
    return { rules, bad };
}
/** Does one value satisfy the condition? Same rules as colCondOk: empty values fail numeric and date conditions; text is folded and case-insensitive. */
export function condHit(cond: ColCond, v: Prim): boolean {
    if (cond.kind === "text") return v !== null && v !== undefined && v !== "" && textHit(foldText(String(v), true), cond);
    let x: number;
    if (cond.kind === "num") { if (typeof v !== "number" || isNaN(v)) return false; x = v; if (cond.lo !== null && (cond.loInc ? x < cond.lo : x <= cond.lo)) return false; if (cond.hi !== null && (cond.hiInc ? x > cond.hi : x >= cond.hi)) return false; return true; }
    if (!(v instanceof Date) || isNaN(v.getTime())) return false; x = v.getTime();
    return !(cond.lo !== null && x < cond.lo) && !(cond.hi !== null && x >= cond.hi);
}
/** Color of x on a scale: linear in RGB between the low and high colors (with a middle color at the midpoint of the range); every value equal = the high color. */
function scaleColor(cs: ReadonlyArray<string>, lo: number, hi: number, x: number): string {
    let t = hi > lo ? (x - lo) / (hi - lo) : 1; t = Math.max(0, Math.min(1, t));
    let a = cs[0], b = cs[cs.length - 1];
    if (cs.length === 3) { if (t <= 0.5) { b = cs[1]; t = t * 2; } else { a = cs[1]; t = (t - 0.5) * 2; } }
    const ch = (h: string, k: number) => parseInt(h.slice(1 + k * 2, 3 + k * 2), 16);
    const v = [0, 1, 2].map(k => Math.round(ch(a, k) + (ch(b, k) - ch(a, k)) * t).toString(16).padStart(2, "0"));
    return ("#" + v.join("")).toUpperCase();
}
/** Fill and text color of a total cell of column c: the first matching rule marked "totals" (a color scale never applies to a total). */
export function totalColor(rules: ReadonlyArray<ColorRule>, c: number, v: Prim): { bg: string; fg: string } {
    const out = { bg: "", fg: "" }; if (v === null || v === undefined) return out;
    for (const r of rules) {
        if (r.c !== c || !r.tot || r.scale || r.src !== undefined || (r.font ? out.fg : out.bg)) continue;
        if (r.conds.every(q => condHit(q, v))) { if (r.font) out.fg = r.color; else out.bg = r.color; }
    }
    return out;
}
/** Range [lo, hi] of the numeric values of a column (null when it has none). */
function numRange(vs: ArrayLike<Prim>, n: number): [number, number] | null {
    let lo = Infinity, hi = -Infinity;
    for (let i = 0; i < n; i++) { const v = vs[i]; if (typeof v === "number" && !isNaN(v)) { if (v < lo) lo = v; if (v > hi) hi = v; } }
    return lo <= hi ? [lo, hi] : null;
}
/** Per-row colors of every column that has rules (indexed by column); a column without rules is undefined, so no arrays are allocated for it.
 *  gbg / gfg: the fill / text color of that column comes from a color scale (too many colors to list for sort or filter by color). */
export function ruleColors(rules: ReadonlyArray<ColorRule>, cols: ReadonlyArray<{ values: ArrayLike<Prim> }>, n: number): Array<{ bg: string[]; fg: string[]; gbg?: boolean; gfg?: boolean } | undefined> {
    const out: Array<{ bg: string[]; fg: string[]; gbg?: boolean; gfg?: boolean } | undefined> = new Array(cols.length);
    for (let c = 0; c < cols.length; c++) {
        const rs = rules.filter(r => r.c === c); if (!rs.length) continue;
        const bgR = rs.filter(r => !r.font), fgR = rs.filter(r => r.font), vs = cols[c].values, bg = new Array<string>(n).fill(""), fg = new Array<string>(n).fill("");
        const rng = rs.some(r => r.scale) ? numRange(vs, n) : null;
        const hit = (r: ColorRule, v: Prim, i: number): string => r.src !== undefined ? fieldColor(cols[r.src].values[i]) : r.scale ? (rng && typeof v === "number" && !isNaN(v) ? scaleColor(r.scale, rng[0], rng[1], v) : "") : r.conds.every(q => condHit(q, v)) ? r.color : "";
        for (let i = 0; i < n; i++) {
            const v = vs[i];
            for (const r of bgR) { const x = hit(r, v, i); if (x) { bg[i] = x; break; } }
            for (const r of fgR) { const x = hit(r, v, i); if (x) { fg[i] = x; break; } }
        }
        const o: { bg: string[]; fg: string[]; gbg?: boolean; gfg?: boolean } = { bg, fg };
        if (bgR.some(r => r.scale)) o.gbg = true; if (fgR.some(r => r.scale)) o.gfg = true;
        out[c] = o;
    }
    return out;
}

// ---------------------------------------------------------------- Sort by color and filter by color (like Excel)
/** Counts colors over the given rows ("" = no color); rc = ruleColors result for that column (no rules = every row has no color). */
export function colorTally(rc: { bg: string[]; fg: string[] } | undefined, rows: ArrayLike<number>, font: boolean): Map<string, number> {
    const m = new Map<string, number>(), a = rc ? (font ? rc.fg : rc.bg) : null;
    for (let j = 0; j < rows.length; j++) { const k = a ? a[rows[j]] || "" : ""; m.set(k, (m.get(k) || 0) + 1); }
    return m;
}
/** Rank for sorting the chosen color first: that color = 0, everything else = 1. */
export function colorRank(rc: { bg: string[]; fg: string[] } | undefined, n: number, color: string, font: boolean): Uint8Array {
    const r = new Uint8Array(n).fill(1), a = rc ? (font ? rc.fg : rc.bg) : null;
    if (a) for (let i = 0; i < n; i++) if ((a[i] || "") === color) r[i] = 0;
    return r;
}
type Span = { lo: number | null; loInc: boolean; hi: number | null; hiInc: boolean };
/** Range of a rule (all conditions ANDed); a text rule gives null. */
function spanOf(conds: ColCond[]): Span | null {
    const s: Span = { lo: null, loInc: true, hi: null, hiInc: true };
    for (const q of conds) {
        if (q.kind === "text") return null;
        const loInc = q.kind === "num" ? q.loInc : true, hiInc = q.kind === "num" ? q.hiInc : false;
        if (q.lo !== null && (s.lo === null || q.lo > s.lo || (q.lo === s.lo && !loInc))) { s.lo = q.lo; s.loInc = loInc; }
        if (q.hi !== null && (s.hi === null || q.hi < s.hi || (q.hi === s.hi && !hiInc))) { s.hi = q.hi; s.hiInc = hiInc; }
    }
    return s;
}
function spansMeet(a: Span, b: Span): boolean {
    const below = (x: Span, y: Span) => x.hi !== null && y.lo !== null && (x.hi < y.lo || (x.hi === y.lo && !(x.hiInc && y.loInc)));
    return !below(a, b) && !below(b, a);
}
/** Can the color (fill or font) of column c be expressed as column search box text? If so the model filters the whole dataset, even at 100M rows.
 *  Yes when: the color comes from exactly one rule, the rule has conditions, they can be written as one condition, and no earlier rule on the same slot overlaps its range (the first matching rule wins). */
export function colorAsCond(rules: ReadonlyArray<ColorRule>, c: number, color: string, font: boolean): string | null {
    if (!color) return null;
    const ch = rules.filter(r => r.c === c && r.font === font), mine = ch.filter(r => r.color === color);
    if (mine.length !== 1) return null;
    const r = mine[0], at = ch.indexOf(r), raw = r.raw || [];
    if (!r.conds.length || raw.length !== r.conds.length) return null;
    const sp = spanOf(r.conds);
    for (let k = 0; k < at; k++) {
        const e = ch[k]; if (!e.conds.length) return null;
        const es = spanOf(e.conds); if (!es || !sp || spansMeet(es, sp)) return null;
    }
    if (raw.length === 1) return raw[0];
    if (sp && r.conds.every(q => q.kind === "num") && sp.lo !== null && sp.hi !== null && sp.loInc && sp.hiInc) return `${sp.lo}..${sp.hi}`;
    return null;
}

/** Distinct values of one column: u = representative values (first seen), ix = row -> distinct index; equality follows key() (empties merge, dates compare by the full key). */
export interface ColIx { u: Prim[]; ix: Uint32Array; nanOdd: boolean; simple: boolean }   // simple: every non-empty value is SIMPLE_ASCII text (simpleCmp can replace the Collator). nanOdd: contains NaN (isEmpty but its key is not empty), so the rank-based grouping shortcut cannot be used.
/** Runs a stepwise generator to completion without pausing. */
function drain<T>(g: Generator<void, T>): T { let r = g.next(); while (!r.done) r = g.next(); return r.value; }
export function buildColIx(values: ReadonlyArray<Prim>, n: number): ColIx { return drain(buildColIxGen(values, n)); }
/** Stepwise distinct-index builder: yields every 16,384 rows so idle work after load does not block interaction; the result equals buildColIx. */
export function* buildColIxGen(values: ReadonlyArray<Prim>, n: number): Generator<void, ColIx> {
    const u: Prim[] = [], ix = new Uint32Array(n), m = new Map<unknown, number>(), dm = new Map<string, number>(), tm = new Map<number, number>(); let empty = -1;
    for (let i = 0; i < n; i++) {
        if ((i & 16383) === 16383) yield;
        const v = values[i]; let k: number | undefined;
        if (v === null || v === undefined || v === "" || (v instanceof Date && isNaN(v.getTime()))) { if (empty < 0) { empty = u.length; u.push(v); } k = empty; }
        else if (v instanceof Date) {   // dates: cache the index by the real timestamp (plain number, fast); compute the text key only for a new timestamp (equal keys = same value)
            const t = v.getTime(); k = tm.get(t);
            if (k === undefined) { const ks = key(v); k = dm.get(ks); if (k === undefined) { k = u.length; u.push(v); dm.set(ks, k); } tm.set(t, k); }
        }
        else { k = m.get(v); if (k === undefined) { k = u.length; u.push(v); m.set(v, k); } }
        ix[i] = k;
    }
    let nanOdd = false; for (let k = 0; k < u.length; k++) { if ((k & 65535) === 65535) yield; const v = u[k]; if (typeof v === "number" && isNaN(v)) { nanOdd = true; break; } }
    let simple = true; for (let k = 0; k < u.length; k++) { if ((k & 65535) === 65535) yield; const v = u[k]; if (v === null || v === undefined || v === "" || (v instanceof Date && isNaN(v.getTime()))) continue; if (typeof v !== "string" || !SIMPLE_ASCII.test(v)) { simple = false; break; } }
    if (simple && !simpleCmpTrusted()) simple = false;   // the ICU here does not match the verified one: use the Collator everywhere
    return { u, ix, nanOdd, simple };
}

/** Distinct whose label is computed on first read (hundreds of thousands of distinct values, but the menu shows only 500 rows). */
class LazyDistinct implements Distinct {
    private _l: string | undefined; private _k: string | undefined;
    sum: number | null = null; fl?: string;
    constructor(readonly raw: Prim, private readonly format: string | undefined, readonly count: number, readonly uid: number = -1) {}   // uid = distinct index in ColIx (used to read the prepared ranks)
    get key(): string { return this._k === undefined ? (this._k = key(this.raw)) : this._k; }
    get label(): string { return this._l === undefined ? (this._l = this.key === "\u0000" ? LBL.blank : fmt(this.raw, this.format)) : this._l; }
}

/** Unsorted distinct values of column c within rows (like distinct, but unsorted and without totals). */
export function distinctRaw(cols: Col[], c: number, rows: number[]): Distinct[] {
    const m = new Map<string, Distinct>();
    for (const i of rows) {
        const v = cols[c].values[i], k = key(v); let d = m.get(k);
        if (!d) { d = { key: k, label: k === "\u0000" ? LBL.blank : fmt(v, cols[c].format), count: 0, sum: null, raw: v }; m.set(k, d); }
        d.count++;
    }
    return [...m.values()];
}

/** Entries for the filter menu: the first k values in sort order, but the empty value (if any) is always pinned to the top (otherwise an empty value sorted last could fall outside the first 500 and be impossible to tick). */
export function menuTop(ds: Distinct[], k: number, simple = false, ru?: Uint32Array | null): Distinct[] {
    const b = ds.find(d => d.key === "\u0000"); if (!b) return topSorted(ds, k, simple, ru);
    return [b, ...topSorted(ds.filter(d => d !== b), k - 1, simple, ru)];
}
/** The first k of ds in the same order distinct() sorts (empty last, cmp on raw values, ties in original order), without sorting the whole set when k is much smaller than the count. */
export function topSorted(ds: Distinct[], k: number, simple = false, ru?: Uint32Array | null): Distinct[] {
    const E = "\u0000";
    // ru = prepared rank per distinct value (ranksIfReady): compares plain numbers, no Collator call; usable when every item is a LazyDistinct from distinctOf (has a uid) and the column has no NaN (ColIx.nanOdd is false)
    const useRu = !!ru && ds.length > 0 && (ds[0] as LazyDistinct).uid >= 0;
    const c = useRu ? (a: Distinct, b: Distinct) => (ru as Uint32Array)[(a as LazyDistinct).uid] - (ru as Uint32Array)[(b as LazyDistinct).uid] : (a: Distinct, b: Distinct) => (a.key === E ? (b.key === E ? 0 : 1) : b.key === E ? -1 : simple ? simpleCmp(a.raw as string, b.raw as string) : cmp(a.raw, b.raw));   // simple = every non-empty value is SIMPLE_ASCII (ColIx.simple)
    if (ds.length <= k * 4) return ds.slice().sort(c).slice(0, k);
    const top: Array<[Distinct, number]> = [];   // sorted, at most k long; the second element is the original position (breaks ties)
    const less = (a: [Distinct, number], b: [Distinct, number]) => { const r = c(a[0], b[0]); return r !== 0 ? r < 0 : a[1] < b[1]; };
    for (let i = 0; i < ds.length; i++) {
        const e: [Distinct, number] = [ds[i], i];
        if (top.length === k && !less(e, top[k - 1])) continue;
        let lo = 0, hi = top.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (less(top[mid], e)) lo = mid + 1; else hi = mid; }
        top.splice(lo, 0, e); if (top.length > k) top.pop();
    }
    return top.map(x => x[0]);
}

/** Chunked sort: sorts each chunk with the engine's sort, then merges adjacent runs pairwise, yielding between chunks and every 32,768 merged items. Stable (the left run wins ties); the result equals arr.slice().sort(c). */
function* chunkSortMerge<T>(arr: T[], c: ((a: T, b: T) => number) | undefined, chunk: number): Generator<void, T[]> {
    let runs: T[][] = [];
    for (let a = 0; a < arr.length; a += chunk) { runs.push(arr.slice(a, a + chunk).sort(c)); yield; }
    const le = c ? (x: T, y: T) => c(x, y) <= 0 : (x: T, y: T) => (x as unknown as string) <= (y as unknown as string);
    while (runs.length > 1) {
        const next: T[][] = [];
        for (let q = 0; q < runs.length; q += 2) {
            if (q + 1 >= runs.length) { next.push(runs[q]); continue; }
            const A = runs[q], B = runs[q + 1], out = new Array<T>(A.length + B.length); let i = 0, j = 0, o = 0;
            while (i < A.length && j < B.length) { out[o++] = le(A[i], B[j]) ? A[i++] : B[j++]; if ((o & 32767) === 0) yield; }
            while (i < A.length) out[o++] = A[i++];
            while (j < B.length) out[o++] = B[j++];
            next.push(out); yield;
        }
        runs = next;
    }
    return runs[0] || [];
}

/**
 * Folded-text index for the whole table: per column it stores the folded displayed text (fmt) of each distinct value only, plus a per-row pointer to that value. Built once on the first search of a dataset
 * (new data = new instance). Each search term is matched with includes against the distinct values, then only columns with at least one hit are scanned by row; results equal the plain visibleRows scan exactly.
 * Values that fmt renders differently must not be merged, so the raw value is the key (dates by timestamp; -0 is kept apart from 0 because the negative section of a format can differ).
 */
export class SearchIndex {
    private cols: Array<{ u: string[]; ix: Uint32Array }> | null = null;
    constructor(private readonly src: Col[], private readonly n: number) {}
    private build() {
        const n = this.n;
        this.cols = this.src.map(c => {
            const u: string[] = [], ix = new Uint32Array(n), m = new Map<unknown, number>(), dm = new Map<number, number>(); let negZero = -1;
            if (c.formats) {   // per-row format strings (dynamic format): the same value can read differently on each row, so dedupe on value and format together, as the cells show them
                const fm = new Map<string, number>();
                for (let i = 0; i < n; i++) { const v = c.values[i], f = cellFormat(c, i) || "", key = (v instanceof Date ? "d" + v.getTime() : typeof v + ":" + String(v) + (typeof v === "number" && v === 0 && 1 / v < 0 ? "-" : "")) + "\u0001" + f;
                    let k = fm.get(key); if (k === undefined) { k = u.length; u.push(foldText(fmt(v, f || undefined), true)); fm.set(key, k); } ix[i] = k; }
                return { u, ix };
            }
            for (let i = 0; i < n; i++) {
                const v = c.values[i]; let k: number | undefined;
                if (v instanceof Date) k = dm.get(v.getTime());
                else if (typeof v === "number" && v === 0 && 1 / v < 0) k = negZero >= 0 ? negZero : undefined;
                else k = m.get(v);
                if (k === undefined) {
                    k = u.length; u.push(foldText(fmt(v, c.format), true));
                    if (v instanceof Date) dm.set(v.getTime(), k); else if (typeof v === "number" && v === 0 && 1 / v < 0) negZero = k; else m.set(v, k);
                }
                ix[i] = k;
            }
            return { u, ix };
        });
    }
    // ---- Per-column distinct data, shared by sorting (ranks) and the filter menu (distinct); built on first use and kept until the data changes ----
    private cix: Array<ColIx | undefined> = [];
    private rkc: Array<{ rr: Uint32Array; ru: Uint32Array; empty: number } | undefined> = [];
    private ord: Array<string[] | undefined> = []; private ordSig: string[] = []; private pgCol = -1;
    /** Custom sort orders to rank with (see View.orders); a column whose order changed gets its ranks rebuilt. */
    useOrders(orders?: Map<number, string[]>): void {
        const m = Math.max(this.src.length, this.ordSig.length);
        for (let c = 0; c < m; c++) {
            const o = orders && orders.get(c), sig = o && o.length ? o.join("\u0001") : "";
            if (sig === (this.ordSig[c] || "")) continue;
            this.ordSig[c] = sig; this.ord[c] = sig ? o : undefined; this.rkc[c] = undefined;
            if (this.pg && this.pgCol === c) this.pg = null;   // an idle rank build in progress used the old order
        }
    }
    private dsc: Array<Distinct[] | undefined> = [];
    private fuc: Array<string[] | undefined> = [];
    /** Folded displayed text of each distinct value (same order as colIx(c).u), used by the per-column search boxes. */
    foldU(c: number): string[] { const hit = this.fuc[c]; if (hit) return hit; const fm = this.src[c].format; return (this.fuc[c] = this.colIx(c).u.map(v => foldText(fmt(v, fm), true))); }
    colIx(c: number): ColIx { return this.cix[c] || (this.cix[c] = buildColIx(this.src[c].values, this.n)); }
    /** Rank of each row in column c in cmp order (values that cmp treats as equal share a rank); empty values get the rank empty (the largest). */
    ranks(c: number): { rr: Uint32Array; ru: Uint32Array; empty: number } { return this.rkc[c] || drain(this.ranksGen(c, false)); }
    /** Ranks if already prepared (never builds them). */
    ranksIfReady(c: number): { rr: Uint32Array; ru: Uint32Array; empty: number } | undefined { return this.rkc[c]; }
    colIxIfReady(c: number): ColIx | undefined { return this.cix[c]; }
    private *colIxGen(c: number): Generator<void, ColIx> {
        const hit = this.cix[c]; if (hit) return hit;
        const ci = yield* buildColIxGen(this.src[c].values, this.n);
        return this.cix[c] || (this.cix[c] = ci);
    }
    /**
     * Rank builder: sliced=true yields in short steps (sorts in small chunks and merges them), used for idle time after load; sliced=false runs in one go (the original path). Results are identical.
     * Values that compare equal (c2 = 0) share a rank; empty values get the rank empty (the largest).
     */
    *ranksGen(c: number, sliced: boolean): Generator<void, { rr: Uint32Array; ru: Uint32Array; empty: number }> {
        const hit = this.rkc[c]; if (hit) return hit;
        const ci = yield* this.colIxGen(c), u = ci.u, m = u.length, ids: number[] = [];
        for (let k = 0; k < m; k++) { if (sliced && (k & 65535) === 65535) yield; if (!isEmpty(u[k])) ids.push(k); }
        let allNum = true, allDate = true, allStr = true;
        for (let q = 0; q < ids.length; q++) { if (sliced && (q & 65535) === 65535) yield; const v = u[ids[q]]; if (typeof v !== "number") allNum = false; if (!(v instanceof Date)) allDate = false; if (typeof v !== "string") allStr = false; }
        const rk = new Uint32Array(m); let r = 0;
        if (ids.length > 64 && allStr && ci.simple) {
            // Large sets of pure ASCII text (e.g. a million job codes): sort by a lowercase, hyphen-free key plus a sequence number using the engine's plain sort (no pairwise comparator), then split groups that differ only in case with simpleCmp. Same result as the original path (verified against the Collator on random data)
            const mm = ids.length; let keys = new Array<string>(mm);
            for (let j = 0; j < mm; j++) { if (sliced && (j & 32767) === 32767) yield; const x = u[ids[j]] as string, pk = (x.indexOf("-") >= 0 ? x.replace(/-/g, "") : x).toLowerCase(); keys[j] = pk + "\u0000" + String.fromCharCode((j >>> 16) & 255, (j >>> 8) & 255, j & 255); }   // the key ends in single-byte characters only (<= 255) so the engine sort is fast (two-byte text is about 3x slower)
            if (sliced && mm > 65536) keys = yield* chunkSortMerge(keys, undefined, 32768); else keys.sort();
            let prev = "", grp: number[] = [];
            const flush = () => {
                if (grp.length > 1) { grp.sort((a, b) => simpleCmp(u[ids[a]] as string, u[ids[b]] as string)); }
                for (let g = 0; g < grp.length; g++) { if (g > 0 && simpleCmp(u[ids[grp[g - 1]]] as string, u[ids[grp[g]]] as string) !== 0) r++; rk[ids[grp[g]]] = r; }
            };
            for (let t = 0; t < mm; t++) {
                if (sliced && (t & 65535) === 65535) yield;
                const kk = keys[t], n2 = kk.length, j = (kk.charCodeAt(n2 - 3) << 16) | (kk.charCodeAt(n2 - 2) << 8) | kk.charCodeAt(n2 - 1), pk = kk.slice(0, n2 - 4);
                if (t > 0 && pk !== prev) { flush(); r++; grp = []; }
                grp.push(j); prev = pk;
            }
            if (grp.length) flush();
        } else {
            let c2: (a: number, b: number) => number;
            if (ids.length && allNum) c2 = (a, b) => (u[a] as number) - (u[b] as number);
            else if (ids.length && allDate) c2 = (a, b) => (u[a] as Date).getTime() - (u[b] as Date).getTime();
            else if (ids.length && allStr) { c2 = ci.simple ? (a, b) => simpleCmp(u[a] as string, u[b] as string) : (a, b) => COLLATOR.compare(u[a] as string, u[b] as string); }
            else c2 = (a, b) => cmp(u[a], u[b]);
            let sorted = ids;
            if (sliced && ids.length > 16384) sorted = yield* chunkSortMerge(ids, c2, 16384); else ids.sort(c2);   // stable sort: equal values keep their original order
            for (let j = 0; j < sorted.length; j++) { if (sliced && (j & 65535) === 65535) yield; if (j > 0 && c2(sorted[j - 1], sorted[j]) !== 0) r++; rk[sorted[j]] = r; }
        }
        let empty = ids.length ? r + 1 : 0;
        const ol = this.ord[c], sig = this.ordSig[c] || "";
        if (ol && ol.length) {   // custom order: listed values take their position, the rest keep their normal order after them
            const pos = new Map<string, number>(); ol.forEach((k, p) => { if (!pos.has(k)) pos.set(k, p); });
            const L0 = ol.length; for (const k of ids) { const p = pos.get(key(u[k])); rk[k] = p !== undefined ? p : L0 + rk[k]; }
            empty += L0;
        }
        for (let k = 0; k < m; k++) if (isEmpty(u[k])) rk[k] = empty;
        const rr = new Uint32Array(this.n), ix = ci.ix; for (let i = 0; i < this.n; i++) { if (sliced && (i & 131071) === 131071) yield; rr[i] = rk[ix[i]]; }
        const res = { rr, ru: rk, empty };
        if ((this.ordSig[c] || "") !== sig) return res;   // the order changed while this was being built: do not cache it
        return this.rkc[c] || (this.rkc[c] = res);
    }
    // ---- Idle work after load: prepare the index and ranks of every column ahead of time in short steps, so the first click to sort, group or open a menu costs the same as the second ----
    private pq: number[] = []; private pg: Generator<void, unknown> | null = null; private pbytes = 0; private pcap = 0;
    /** Starts the prebuild queue: maxBytes = ceiling on extra memory to use (index + ranks take about 8 bytes per row per column); columns go left to right. */
    startPrebuild(maxBytes: number): void { this.pq = this.src.map((_, i) => i); this.pg = null; this.pbytes = 0; this.pcap = maxBytes; }
    /** Continues the prebuild for about budgetMs; returns true when the queue is empty (always does at least one short step). */
    prebuildStep(budgetMs: number): boolean {
        const t0 = typeof performance !== "undefined" ? performance.now() : Date.now(), now = () => (typeof performance !== "undefined" ? performance.now() : Date.now());
        do {
            if (!this.pg) {
                let c = -1;
                while (this.pq.length) { const x = this.pq.shift() as number; if (!this.rkc[x]) { c = x; break; } }
                if (c < 0) return true;
                if (this.pbytes + this.n * 8 > this.pcap) { this.pq = []; return true; }
                this.pbytes += this.n * 8; this.pg = this.ranksGen(c, true); this.pgCol = c;
            }
            const r = this.pg.next(); if (r.done) this.pg = null;
        } while (now() - t0 < budgetMs);
        return !this.pg && this.pq.length === 0;
    }
    /** Sorts rows in place by sorts using the ranks; identical to sorting with cmp for every row (empty always last for both directions, ties in row order). */
    sortRows(rows: number[], sorts: Sort[]): void {
        const rs = sorts.map(s => ({ ...this.ranks(s.col), dir: s.dir })), m = rows.length, n = this.n;
        if (rs.length === 1) {
            const { rr, empty, dir } = rs[0], keys = new Float64Array(m), nn = n || 1;
            for (let j = 0; j < m; j++) { const i = rows[j], r = rr[i]; keys[j] = ((r === empty ? empty : dir === 1 ? r : empty - 1 - r) * nn) + i; }
            keys.sort();
            for (let j = 0; j < m; j++) { const k = keys[j]; rows[j] = k - Math.floor(k / nn) * nn; }
            return;
        }
        rows.sort((a, b) => {
            for (const s of rs) { const x = s.rr[a], y = s.rr[b]; if (x === y) continue; const ex = x === s.empty, ey = y === s.empty; if (ex || ey) return ex ? 1 : -1; return s.dir * (x < y ? -1 : 1); }
            return a - b;
        });
    }
    /** Unsorted distinct values of column c within rows (null = all rows), in first-seen order; labels are computed on first read; the all-rows result is cached. */
    distinctOf(c: number, rows: ArrayLike<number> | null): Distinct[] {
        if (!rows && this.dsc[c]) return this.dsc[c] as Distinct[];
        const ci = this.colIx(c), cnt = new Uint32Array(ci.u.length), ix = ci.ix, first: number[] = [];
        if (rows) for (let j = 0; j < rows.length; j++) { const k = ix[rows[j]]; if (cnt[k]++ === 0) first.push(k); }
        else for (let i = 0; i < this.n; i++) { const k = ix[i]; if (cnt[k]++ === 0) first.push(k); }
        const fm = this.src[c].format, out: Distinct[] = first.map(k => new LazyDistinct(ci.u[k], fm, cnt[k], k));
        if (!rows) this.dsc[c] = out;
        return out;
    }
    /** Row matcher for search term q (folded, non-empty): true when any column's displayed text contains q. */
    matcher(q: string): (i: number) => boolean {
        if (!this.cols) this.build();
        const act: Array<{ hit: Uint8Array; ix: Uint32Array }> = [];
        for (const c of this.cols!) {
            const hit = new Uint8Array(c.u.length); let any = false;
            for (let k = 0; k < c.u.length; k++) if (c.u[k].includes(q)) { hit[k] = 1; any = true; }
            if (any) act.push({ hit, ix: c.ix });
        }
        const m = act.length;
        return (i: number) => { for (let j = 0; j < m; j++) if (act[j].hit[act[j].ix[i]] === 1) return true; return false; };
    }
}

/** Rows that pass every column filter (Excel-style ticks = keep only keys in the set) and the search term (matched with foldText against the displayed text), then sorted with a stable order.
 *  idx = folded-text index of this dataset (omitted: folds on the fly per call, same result). */
export function visibleRows(cols: Col[], n: number, v: View, idx?: SearchIndex): number[] {
    const q = foldText(v.search, true);
    const out: number[] = [];
    let some: ((i: number) => boolean) | null = null;
    if (q) {
        if (idx) some = idx.matcher(q);
        else {
            const folded = new Map<string, string>();   // labels repeat heavily: fold each once per search
            const fold = (t: string): string => { let r = folded.get(t); if (r === undefined) { r = foldText(t, true); folded.set(t, r); } return r; };
            some = (i: number) => cols.some(c => fold(fmt(c.values[i], cellFormat(c, i))).includes(q));
        }
    }
    const ccs = colConds(cols, v);
    if (ccs.length && !idx) idx = new SearchIndex(cols, n);
    if (idx && (v.filters.size > 0 || ccs.length > 0)) {
        // column filters are evaluated once per distinct value (a per-value allow table), then once per row per column, with no key computation per row; same result as before (values with equal keys are already merged into one id)
        const fl = [...v.filters].map(([c, set]) => { const ci = idx!.colIx(c), ok = new Uint8Array(ci.u.length); for (let k = 0; k < ok.length; k++) if (passKey(set, key(ci.u[k]))) ok[k] = 1; return { ix: ci.ix, ok }; });
        for (const x of ccs) fl.push({ ix: idx.colIx(x.c).ix, ok: colCondOk(cols, x.c, x.cond, idx) });   // per-column search boxes
        for (let i = 0; i < n; i++) {
            let ok = true;
            for (let f = 0; f < fl.length; f++) if (!fl[f].ok[fl[f].ix[i]]) { ok = false; break; }
            if (ok && some) ok = some(i);
            if (ok) out.push(i);
        }
    } else for (let i = 0; i < n; i++) {
        let ok = true;
        for (const [c, set] of v.filters) if (!passKey(set, key(cols[c].values[i]))) { ok = false; break; }
        if (ok && some) ok = some(i);
        if (ok) out.push(i);
    }
    if (v.orders && v.orders.size && v.sorts.some(s => v.orders!.has(s.col)) && !idx) idx = new SearchIndex(cols, n);
    if (idx) idx.useOrders(v.orders);
    if (v.sorts.length && idx && out.length > 1) idx.sortRows(out, v.sorts);
    else if (v.sorts.length) {
        const sk = v.sorts.map(s => ({ vals: cols[s.col].values, dir: s.dir }));
        out.sort((a, b) => {
            for (const s of sk) {
                const x = s.vals[a], y = s.vals[b];
                if (typeof x === "string" && typeof y === "string" && x !== "" && y !== "") { const r = COLLATOR.compare(x, y); if (r) return (r > 0 ? 1 : -1) * s.dir; continue; }   // both non-empty text: no need to check for empties
                const r = cmp(x, y); if (r) return (r > 0 ? 1 : -1) * (eq0(x) || eq0(y) ? 1 : s.dir);
            }
            return a - b;
        });
    }
    return out;
}
const eq0 = isEmpty;   // empty stays last for both ascending and descending

/** Splits pasted text into a list (newline, ";", ",", tab), trimming whitespace and dropping empty items. */
export function parseList(s: string): string[] {
    return s.split(/[\n;,\t]+/).map(x => x.trim()).filter(Boolean);
}

/** Matches a pasted list against the column values by displayed label (compared with foldText: case-insensitive, ignores decomposed sara am, invisible characters and full-width forms). Returns the keys found and the items not found. */
export function matchList(items: string[], ds: Distinct[]): { keys: Set<string>; missing: string[] } {
    let by = BY_CACHE.get(ds);   // folded label -> key table, built once per distinct-value list (typing in the paste box does not rebuild it)
    if (!by) {
    by = new Map<string, string | Set<string>>();   // a unique folded label stores its key directly (no Set per value, so a million values stay fast); only duplicates become a Set
    for (const d of ds) { const k = d.fl ?? (d.fl = foldText(d.label, true)); const cur = by.get(k); if (cur === undefined) by.set(k, d.key); else if (typeof cur === "string") { if (cur !== d.key) by.set(k, new Set([cur, d.key])); } else cur.add(d.key); }
    BY_CACHE.set(ds, by);
    }
    const keys = new Set<string>(), missing: string[] = [];
    for (const it of items) { const ks = by.get(foldText(it, true)); if (ks === undefined) missing.push(it); else if (typeof ks === "string") keys.add(ks); else ks.forEach(k => keys.add(k)); }
    return { keys, missing };
}
const BY_CACHE = new WeakMap<Distinct[], Map<string, string | Set<string>>>();

/** Which groups are collapsed. Default is every group at every level collapsed (summary rows only); Expand all flips the default and the caret flips one group. */
export class GroupFold {
    private open = false; private flip = new Set<string>();
    /** Is this group collapsed? */
    has(path: string): boolean { return this.open ? this.flip.has(path) : !this.flip.has(path); }
    /** Collapse one group. */
    add(path: string): void { if (this.open) this.flip.add(path); else this.flip.delete(path); }
    /** Expand one group. */
    delete(path: string): void { if (this.open) this.flip.delete(path); else this.flip.add(path); }
    /** Back to the default: everything collapsed. */
    clear(): void { this.open = false; this.flip.clear(); }
    collapseAll(): void { this.clear(); }
    expandAll(): void { this.open = true; this.flip.clear(); }
}

const EMPTY = "\u0000";
/** A row to draw after grouping: a group header (g) or a data row (i). */
export type Item = { g: true; level: number; path: string; label: string; count: number; sums: Prim[]; rows: number[] } | { g: false; i: number };

/** Totals of rows rs per measure column using the column's aggregation kind (sum, min, max); no roll or no value = null. Used for group totals and the Total row at the bottom of the table. */
export function rollUp(cols: Col[], rs: number[], measures: number[]): Prim[] {
    return measures.map(mi => {
        const r = cols[mi].roll; if (!r) return null;
        let s: Prim = null; const a = new Acc();
        for (const i of rs) {
            const x = cols[mi].values[i];
            if (isEmpty(x)) continue;
            if (r === "sum") { if (typeof x === "number") { a.add(x); s = a.v; } }
            else if (s === null || (r === "min" ? cmp(x, s) < 0 : cmp(x, s) > 0)) s = x;
        }
        return s;
    });
}
const ONE = new Acc();
/** rollUp for a single row (identical to rollUp(cols, [i], measures)). */
function rollOne(cols: Col[], i: number, measures: number[]): Prim[] {
    const out: Prim[] = new Array(measures.length);
    for (let k = 0; k < measures.length; k++) {
        const c = cols[measures[k]], r = c.roll; let s: Prim = null;
        if (r) { const x = c.values[i]; if (!isEmpty(x)) { if (r === "sum") { if (typeof x === "number") { ONE.s = 0; ONE.c = 0; ONE.n = 0; ONE.add(x); s = ONE.v; } } else s = x; } }
        out[k] = s;
    }
    return out;
}
/** Groups rows (already sorted) by the columns in groups, level by level.
 *  Group order: if the first sort is a rollable measure, groups sort by their total; otherwise by group value (direction follows that column's sort, ascending by default); (blank) is always last.
 *  Group totals follow each column's roll; no roll = null (the UI shows a dash); a group whose path is in collapsed does not expand its children. */
export function groupItems(cols: Col[], rows: number[], groups: number[], collapsed: { has(path: string): boolean }, measures: number[], sorts: Sort[], idx?: SearchIndex): Item[] {
    const out: Item[] = [];
    const first = sorts[0], bySum = first && measures.indexOf(first.col) >= 0 && cols[first.col].roll ? measures.indexOf(first.col) : -1;
    const sumOf = (rs: number[]) => rs.length === 1 ? rollOne(cols, rs[0], measures) : rollUp(cols, rs, measures);   // single-row groups (a million groups when grouping by a unique column) must not allocate a new accumulator each time
    type G = { k: string; a: number[]; sums: Prim[]; raw: Prim };
    const build = (rs: number[], level: number, prefix: string) => {
        if (level >= groups.length) { for (const i of rs) out.push({ g: false, i }); return; }
        const c = groups[level], s = sorts.find(x => x.col === c), dir = s ? s.dir : 1;
        let gs: G[];
        const ci = idx && !idx.colIx(c).nanOdd ? idx.colIx(c) : null;
        if (ci && idx) {
            // group by the column's distinct index (prepared once per dataset) with no per-row key computation; order groups by rank (no Collator call per pair); same groups and order as the original path
            const ix = ci.ix, lists: Array<number[] | undefined> = new Array(ci.u.length), order: number[] = [];
            for (const i of rs) { const k = ix[i]; let a = lists[k]; if (!a) { a = []; lists[k] = a; order.push(k); } a.push(i); }
            const vals = cols[c].values;
            let ord = order;
            if (bySum < 0 && order.length > 1) {
                const { ru, empty } = idx.ranks(c), m = order.length, keys = new Float64Array(m);
                for (let j = 0; j < m; j++) { const r = ru[order[j]]; keys[j] = ((r === empty ? empty : dir === 1 ? r : empty - 1 - r) * m) + j; }
                keys.sort();
                ord = new Array(m); for (let j = 0; j < m; j++) { const kk = keys[j]; ord[j] = order[kk - Math.floor(kk / m) * m]; }
            }
            gs = ord.map(k => { const a = lists[k] as number[], raw = vals[a[0]]; return { k: key(raw), a, sums: sumOf(a), raw }; });
            if (bySum >= 0) gs.sort((x, y) => {
                if (x.k === EMPTY || y.k === EMPTY) return x.k === y.k ? 0 : x.k === EMPTY ? 1 : -1;
                const r = cmp(x.sums[bySum], y.sums[bySum]); if (r) return (r > 0 ? 1 : -1) * first.dir;
                return dir * cmp(x.raw, y.raw);
            });
        } else {
            const m = new Map<string, number[]>(), raw = new Map<string, Prim>();
            for (const i of rs) { const k = key(cols[c].values[i]); let a = m.get(k); if (!a) { a = []; m.set(k, a); raw.set(k, cols[c].values[i]); } a.push(i); }
            gs = [...m.entries()].map(([k, a]) => ({ k, a, sums: sumOf(a), raw: raw.get(k) as Prim }));
            gs.sort((x, y) => {
                if (x.k === EMPTY || y.k === EMPTY) return x.k === y.k ? 0 : x.k === EMPTY ? 1 : -1;
                if (bySum >= 0) { const r = cmp(x.sums[bySum], y.sums[bySum]); if (r) return (r > 0 ? 1 : -1) * first.dir; }
                return dir * cmp(x.raw, y.raw);
            });
        }
        for (const g of gs) {
            const path = prefix + "\u0001" + g.k;
            out.push({ g: true, level, path, label: g.k === EMPTY ? LBL.blank : fmt(g.raw, cols[c].format), count: g.a.length, sums: g.sums, rows: g.a });
            if (!collapsed.has(path)) build(g.a, level + 1, path);
        }
    };
    build(rows, 0, "");
    return out;
}

/** Table state stored in a visual property (saved with the file and captured by bookmarks). Columns are referenced by queryName, not by position.
 *  Columns that were removed from the visual are dropped silently; invalid text or an unknown version gives null (defaults are used). */
export interface Saved { v: 1; ord?: { k: string; v: string[] }[]; sorts: { k: string; dir: 1 | -1 }[]; filters: { k: string; keys: string[] }[]; search: string; groups: string[]; freeze: number; cs?: { k: string; t: string }[]; w?: { k: string; px: number }[]; h?: string[]; o?: string[]; cl?: { f?: ColorPick; s?: ColorPick }; }
/** Range of column widths (px) the user can set by dragging. */
export const COL_W_MIN = 40, COL_W_MAX = 1200;
export function saveView(colKeys: string[], v: View, groups: number[], freeze: number, widths?: ReadonlyMap<string, number>, hidden?: ReadonlySet<string>, order?: ReadonlyArray<string>): string {
    const s: Saved = { v: 1, sorts: v.sorts.map(x => ({ k: colKeys[x.col], dir: x.dir })), filters: [...v.filters].map(([c, set]) => ({ k: colKeys[c], keys: [...set] })),
        search: v.search, groups: groups.map(c => colKeys[c]), freeze };
    if (v.cs && v.cs.size) s.cs = [...v.cs].filter(([, t]) => t.trim() !== "").map(([c, t]) => ({ k: colKeys[c], t }));
    if (widths && widths.size) s.w = [...widths].filter(([k]) => colKeys.includes(k)).map(([k, px]) => ({ k, px: Math.round(px) }));   // widths the user set by dragging
    if (hidden && hidden.size) s.h = [...hidden].filter(k => colKeys.includes(k));   // columns the user hid
    const okPick = (x?: ColorPick) => !!x && colKeys.includes(x.k);
    if (v.color && (okPick(v.color.f) || okPick(v.color.s))) { s.cl = {}; if (okPick(v.color.f)) s.cl.f = { ...v.color.f! }; if (okPick(v.color.s)) s.cl.s = { ...v.color.s! }; }   // sort and filter by color
    if (v.orders && v.orders.size) { const ord = [...v.orders].filter(([c, ks]) => colKeys[c] !== undefined && ks.length).map(([c, ks]) => ({ k: colKeys[c], v: [...ks] })); if (ord.length) s.ord = ord; }   // custom sort orders
    if (order && order.length) s.o = [...order];   // column order set by dragging (kept in full, even if a column is temporarily removed)
    return JSON.stringify(s);
}
/** State json whose filtering parts (value filters, search, column search boxes, color filter) are taken from another state json (from; empty = none). Used when a table sends its filters to the whole page: Power BI does not hand a page filter back on reopen or after Reset to default, so filters remembered in the browser would leave the table filtered while the page is not. */
export function withFiltersOf(json: string, from: string): string {
    let s: Saved, f: Partial<Saved> = {};
    try { s = JSON.parse(json); } catch (e) { return json; }
    if (!s || s.v !== 1) return json;
    if (from) { try { f = JSON.parse(from) || {}; } catch (e) { f = {}; } }
    s.filters = Array.isArray(f.filters) ? f.filters : []; s.search = typeof f.search === "string" ? f.search : "";
    if (f.cs) s.cs = f.cs; else delete s.cs;
    const cf = f.cl && f.cl.f, cs = s.cl && s.cl.s;
    if (cf || cs) { s.cl = {}; if (cf) s.cl.f = cf; if (cs) s.cl.s = cs; } else delete s.cl;
    return JSON.stringify(s);
}
export function loadView(json: string, colKeys: string[]): { view: View; groups: number[]; freeze: number; widths: Map<string, number>; hidden: Set<string>; order: string[] } | null {
    let s: Saved; try { s = JSON.parse(json); } catch (e) { return null; }
    if (!s || s.v !== 1) return null;
    const at = (k: string) => colKeys.indexOf(k);
    const view: View = { filters: new Map(), search: typeof s.search === "string" ? s.search : "", sorts: [], cs: new Map() };
    for (const x of Array.isArray(s.cs) ? s.cs : []) { const c = x && typeof x.k === "string" ? at(x.k) : -1; if (c >= 0 && typeof x.t === "string" && x.t.trim()) view.cs!.set(c, x.t); }
    for (const x of Array.isArray(s.sorts) ? s.sorts : []) { const c = x && typeof x.k === "string" ? at(x.k) : -1; if (c >= 0 && (x.dir === 1 || x.dir === -1)) view.sorts.push({ col: c, dir: x.dir }); }
    for (const x of Array.isArray(s.ord) ? s.ord : []) { const c = x && typeof x.k === "string" ? at(x.k) : -1; if (c >= 0 && Array.isArray(x.v) && x.v.length) { if (!view.orders) view.orders = new Map(); view.orders.set(c, x.v.filter((k: unknown): k is string => typeof k === "string")); } }
    for (const f of Array.isArray(s.filters) ? s.filters : []) { const c = f && typeof f.k === "string" ? at(f.k) : -1; if (c >= 0 && Array.isArray(f.keys) && f.keys.length) view.filters.set(c, new Set(f.keys.map(String))); }
    const pick = (x: unknown): ColorPick | undefined => { const o = x as ColorPick | undefined; return o && typeof o.k === "string" && colKeys.includes(o.k) && typeof o.color === "string" && (o.color === "" || /^#[0-9A-Fa-f]{3,8}$/.test(o.color)) ? { k: o.k, color: o.color, font: o.font === true } : undefined; };
    if (s.cl && typeof s.cl === "object") { const f = pick(s.cl.f), so = pick(s.cl.s); if (f || so) { view.color = {}; if (f) view.color.f = f; if (so) view.color.s = so; } }
    const groups = (Array.isArray(s.groups) ? s.groups : []).map((k: unknown) => typeof k === "string" ? at(k) : -1).filter(c => c >= 0);
    const widths = new Map<string, number>();
    for (const x of Array.isArray(s.w) ? s.w : []) if (x && typeof x.k === "string" && colKeys.includes(x.k) && typeof x.px === "number" && x.px >= COL_W_MIN && x.px <= COL_W_MAX) widths.set(x.k, Math.round(x.px));
    const hidden = new Set<string>((Array.isArray(s.h) ? s.h : []).filter((k: unknown) => typeof k === "string" && colKeys.includes(k as string)) as string[]);
    if (colKeys.length && colKeys.every(k => hidden.has(k))) hidden.delete(colKeys[colKeys.length - 1]);   // hiding every column is not allowed: at least one must remain
    return { view, groups, freeze: typeof s.freeze === "number" && s.freeze >= 0 ? Math.floor(s.freeze) : 1, widths, hidden,
        order: Array.isArray(s.o) ? (s.o as unknown[]).filter((k): k is string => typeof k === "string") : [] };
}

/** CSV of the visible rows (rows in sorted order) for export: leading BOM so Excel reads Thai, raw numbers without thousands separators, dates as dd/mm/yyyy in local time,
 *  text containing a comma, quote or newline wrapped in quotes, text starting with = + - @ tab or CR prefixed with ' so Excel does not run it as a formula (CSV injection), empty = empty field. */
export function toCsv(cols: Col[], rows: number[]): string { return toCsvCapped(cols, rows, Infinity) as string; }

/** Like toCsv but stops building as soon as the text length exceeds maxChars and returns null (avoids building the whole text before checking the file cap); length counts UTF-16 characters including the BOM and line endings, and the real UTF-8 byte size is always at least this. */
export function toCsvCapped(cols: Col[], rows: number[], maxChars: number): string | null {
    const cell = (v: Prim): string => {
        if (v === null || v === undefined || (typeof v === "number" && isNaN(v)) || (v instanceof Date && isNaN(v.getTime()))) return "";
        let s: string;
        if (v instanceof Date) {   // dd/mm/yyyy, plus the time when the value has one (HH:mm, with :ss when seconds are set)
            s = `${pad(v.getDate())}/${pad(v.getMonth() + 1)}/${v.getFullYear()}`;
            const h = v.getHours(), mi = v.getMinutes(), se = v.getSeconds(); if (h || mi || se) s += ` ${pad(h)}:${pad(mi)}` + (se ? `:${pad(se)}` : "");
        }
        else if (typeof v === "number") return String(v);
        else if (typeof v === "boolean") s = v ? "TRUE" : "FALSE";
        else { s = String(v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; }
        return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    const head = cols.map(c => cell(c.name)).join(",");
    const lines = [head]; let len = 1 + head.length + 2;
    if (len > maxChars) return null;
    for (const i of rows) {
        const line = cols.map(c => cell(c.values[i])).join(",");
        len += line.length + 2; if (len > maxChars) return null;
        lines.push(line);
    }
    return "\uFEFF" + lines.join("\r\n") + "\r\n";
}

/**
 * Pushing filters and search to the whole page: send the full-row ids of every row that passes, only up to PUSH_MAX_ROWS rows (measured in Desktop: worked from 1 to 21 rows, failed at 33); above that nothing is sent.
 * Never send fewer ids than the number of rows passing the filter: for ids that do not cover every column from withCategory the host always expands them to a full-row identity, so only the representative rows get filtered (other pages keep a single item) and in some cases another visual shows an error, a silently wrong result.
 */
export const PUSH_MAX_ROWS = 20;
export function pushRows(rows: number[]): { rows: number[] } | { over: number } {
    return rows.length <= PUSH_MAX_ROWS ? { rows: rows.slice() } : { over: PUSH_MAX_ROWS };
}

/** Limits on the number of ids pushed page-wide, per mode: single-column ids vs multi-column ids (measured in Desktop: with 11-column ids other visuals fail from 33 rows; these values are provisional until the real cap is measured).
 *  Kept for reference only: the few-column id path (planPush) does not work with the real host and must not be called from visual.ts; see pushRows. */
export const PUSH_MAX_ONE = 1000, PUSH_MAX_MULTI = 20;
export type PushPlan = { cols: number[]; groups: number[][] } | { over: number };
/**
 * Plan for pushing filters and search to the whole page: one id per row group (groups[k][0] is the representative row used to build the id with the columns in cols), using the fewest columns that still cover the same row set as rows.
 *  (a) Column header filters only, no search: the filtered columns, one id per distinct combination of their values among the passing rows; this covers exactly the passing rows (every row with those values already passes the filter).
 *  (b) Search active, or (a) exceeds the cap: the first column whose values are unique across the data (uniqueCol), a single column with one id per row; with no unique column, all columns with one id per row.
 *  Exceeding the cap of the last mode tried gives { over: that cap } (nothing is sent).
 */
export function planPush(cols: Col[], nCat: number, rows: number[], view: View, uniqueCol: number): PushPlan {
    if (!view.search.trim() && view.filters.size > 0) {
        const fc = [...view.filters.keys()].sort((a, b) => a - b), cap = fc.length === 1 ? PUSH_MAX_ONE : PUSH_MAX_MULTI;
        const g = new Map<string, number[]>();
        for (const r of rows) {
            const k = fc.length === 1 ? key(cols[fc[0]].values[r]) : fc.map(c => key(cols[c].values[r])).join("\u0001");
            const a = g.get(k); if (a) a.push(r); else { if (g.size >= cap) { g.clear(); break; } g.set(k, [r]); }
        }
        if (g.size > 0) return { cols: fc, groups: [...g.values()] };
    }
    if (uniqueCol >= 0) return rows.length <= PUSH_MAX_ONE ? { cols: [uniqueCol], groups: rows.map(r => [r]) } : { over: PUSH_MAX_ONE };
    return rows.length <= PUSH_MAX_MULTI ? { cols: Array.from({ length: nCat }, (_, i) => i), groups: rows.map(r => [r]) } : { over: PUSH_MAX_MULTI };
}

/**
 * Rows used to measure column width: the first cap rows plus the 32 rows with the longest text in the whole column (counted by characters of the raw value).
 * Measuring only the first 300 rows made a column whose early rows are empty (e.g. a reason column for passed jobs) as narrow as its header, cutting off long text.
 */
export function widthSamples(values: readonly Prim[], cap: number): number[] {
    const n = values.length;
    if (n <= cap) return Array.from({ length: n }, (_, i) => i);
    const TOP = 32;
    const top: Array<[number, number]> = [];   // [length, row], longest first, at most TOP entries
    for (let i = cap; i < n; i++) {
        const v = values[i];
        if (v === null || v === undefined) continue;
        const len = v instanceof Date ? (tod(v) ? (v.getSeconds() || v.getMilliseconds() ? 19 : 16) : 10) : String(v).length;   // dd/mm/yyyy, plus " HH:mm" or " HH:mm:ss" when the value has a time
        if (top.length === TOP && len <= top[TOP - 1][0]) continue;
        let j = top.length < TOP ? top.length : TOP - 1;
        top[j] = [len, i];
        while (j > 0 && top[j - 1][0] < top[j][0]) { const t = top[j - 1]; top[j - 1] = top[j]; top[j] = t; j--; }
    }
    const out = Array.from({ length: cap }, (_, i) => i);
    for (const [, i] of top) out.push(i);
    return out;
}

/** Data bar: value range of a column over the visible rows (always includes zero, the axis sits at zero); non-numeric values are skipped. */
export function barRange(values: ArrayLike<unknown>, rows: ArrayLike<number>): { lo: number; hi: number } {
    let lo = 0, hi = 0;
    for (let k = 0; k < rows.length; k++) { const v = values[rows[k]]; if (typeof v !== "number" || !isFinite(v)) continue; if (v < lo) lo = v; else if (v > hi) hi = v; }
    return { lo, hi };
}
/** Bar position as a percentage of cell width, from the zero axis to the value (clamped to the range edges); a non-number, zero, or zero-width range gives null. */
export function barOf(v: unknown, r: { lo: number; hi: number }): { from: number; to: number; neg: boolean } | null {
    if (typeof v !== "number" || !isFinite(v) || v === 0 || r.hi - r.lo <= 0) return null;
    const w = r.hi - r.lo, axis = (-r.lo / w) * 100, x = (Math.min(r.hi, Math.max(r.lo, v)) - r.lo) / w * 100;
    return v > 0 ? { from: axis, to: x, neg: false } : { from: x, to: axis, neg: true };
}

/** Several saved views (Desktop bookmarks do not restore table state, so views are kept inside the visual itself). */
export interface SavedViewItem { n: string; j: string }
/** At most 12 shortcuts per visual: a list that fits a menu without scrolling, also on a phone. */
export const VIEWS_MAX = 12, VIEW_NAME_MAX = 40;
export function parseViews(text: string): SavedViewItem[] {
    let a: unknown; try { a = JSON.parse(text); } catch (e) { return []; }
    if (!Array.isArray(a)) return [];
    return a.filter((x): x is SavedViewItem => !!x && typeof (x as SavedViewItem).n === "string" && (x as SavedViewItem).n.trim() !== "" && typeof (x as SavedViewItem).j === "string").map(x => ({ n: x.n, j: x.j }));
}
/** A new name cannot be saved when the list is full (the same name can still be overwritten). */
export function viewsFull(list: SavedViewItem[], name: string, max: number = VIEWS_MAX): boolean {
    const n = String(name ?? "").trim().slice(0, VIEW_NAME_MAX); return list.length >= max && !list.some(x => x.n === n);
}
/** Save or overwrite a shortcut, newest first. A full list never drops an old shortcut silently: a new name is refused (the caller tells the user to delete one first). */
export function addView(list: SavedViewItem[], name: string, j: string, max: number = VIEWS_MAX): SavedViewItem[] {
    const n = String(name ?? "").trim().slice(0, VIEW_NAME_MAX); if (!n || viewsFull(list, n, max)) return list;
    return [{ n, j }, ...list.filter(x => x.n !== n)];
}
export function dropView(list: SavedViewItem[], name: string): SavedViewItem[] { return list.filter(x => x.n !== name); }

/** Column order set by dragging: columns present in order are sorted by order within their own group's slots; columns not in order (newly added) keep their position; the input array is not modified. */
export function applyOrder<T>(items: ReadonlyArray<T>, keyOf: (x: T) => string, order: ReadonlyArray<string>): T[] {
    if (!order.length) return items.slice();
    const rank = new Map<string, number>(); order.forEach((k, i) => { if (!rank.has(k)) rank.set(k, i); });
    const slots: number[] = [], known: T[] = [];
    items.forEach((x, i) => { if (rank.has(keyOf(x))) { slots.push(i); known.push(x); } });
    known.sort((a, b) => (rank.get(keyOf(a)) as number) - (rank.get(keyOf(b)) as number));
    const out = items.slice(); slots.forEach((p, j) => { out[p] = known[j]; });
    return out;
}
/** Moves column from to the position of to (dragged onto the to header); unknown keys or the same position return the same order. */
export function moveKey(keys: ReadonlyArray<string>, from: string, to: string): string[] {
    const a = keys.slice(), i = a.indexOf(from), j = a.indexOf(to);
    if (i < 0 || j < 0 || i === j) return a;
    a.splice(i, 1); a.splice(j, 0, from); return a;
}
/** Column order from the mtState text (field o); missing or unreadable gives an empty list (the order then follows the field well). */
export function orderOfState(json: string): string[] {
    try { const o = (JSON.parse(json) as { o?: unknown }).o; return Array.isArray(o) ? o.filter((k): k is string => typeof k === "string") : []; } catch (e) { return []; }
}
/** Sort order held by the host (applyCustomSort, the ... Sort by menu, bookmarks), read from metadata.columns: sort 1 = ascending, 2 = descending, ordered by sortOrder; columns not in the table are skipped. */
export function hostSortsOf(columns: ReadonlyArray<{ queryName?: string; sort?: number; sortOrder?: number }> | undefined, colKeys: ReadonlyArray<string>): Sort[] {
    if (!columns) return [];
    return columns.filter(c => (c.sort === 1 || c.sort === 2) && c.queryName && colKeys.includes(c.queryName))
        .sort((a, b) => (a.sortOrder ?? 0) - (b.sortOrder ?? 0))
        .map(c => ({ col: colKeys.indexOf(c.queryName as string), dir: c.sort === 1 ? 1 : -1 }) as Sort);
}

// ---------------------------------------------------------------- Click-based color rule helpers: build and edit the Color rules text exactly as a user would type it
/** One rule as text "<column>: <condition> [text] <color>"; returns "" when the condition contains ";" or a newline, or the column name contains ":" (it could not be read back). */
export function ruleText(colName: string, cond: string, color: string, font: boolean, tot = false, src = ""): string {
    const c = String(cond ?? "").trim(), n = String(colName ?? "").trim(), sn = String(src ?? "").trim();
    if (sn) return !n || n.includes(":") || /[;\n\r]/.test(n + sn) || sn.includes(":") ? "" : `${n}: ${font ? "text " : ""}from ${sn}`;   // color from a field: no condition, no totals
    if (!n || n.includes(":") || /[;\n\r]/.test(c) || /[;\n\r]/.test(n) || !color) return "";
    return `${n}: ${c ? c + " " : ""}${font ? "text " : ""}${tot ? "totals " : ""}${color}`;
}
const ruleParts = (text: string): string[] => String(text ?? "").split(/[;\n]/).map(x => x.trim()).filter(Boolean);
/** Appends a rule separated by "; ", trimming whitespace and stray separators in the existing text. */
export function addRule(text: string, rule: string): string { return [...ruleParts(text), rule.trim()].filter(Boolean).join("; "); }
/** Removes rule number i (counting non-empty rules only, same order as rulesOfCol); an index that does not exist returns the original text. */
export function removeRule(text: string, i: number): string { const p = ruleParts(text); if (i < 0 || i >= p.length) return text; p.splice(i, 1); return p.join("; "); }
/** Rules of this column (name is case-insensitive) with their index in the whole text, color, and whether it is a font color. */
export function rulesOfCol(text: string, colName: string): Array<{ i: number; text: string; color: string; font: boolean; scale?: string[]; tot?: boolean; src?: string }> {
    const want = String(colName ?? "").trim().toLowerCase(), out: Array<{ i: number; text: string; color: string; font: boolean; scale?: string[]; tot?: boolean; src?: string }> = [];
    ruleParts(text).forEach((p, i) => {
        const ix = p.indexOf(":"); if (ix <= 0 || p.slice(0, ix).trim().toLowerCase() !== want) return;
        const toks = p.slice(ix + 1).trim().split(/\s+/).filter(Boolean), color = toks.length ? colorOfToken(toks[toks.length - 1]) : "";
        const fi = toks.findIndex(w => FROM_WORDS.has(w.toLowerCase()));
        if (fi >= 0 && fi <= 2 && fi < toks.length - 1 && !(fi === toks.length - 2 && colorOfToken(toks[toks.length - 1]))) { out.push({ i, text: p.slice(ix + 1).trim(), color: "", font: toks.slice(0, fi).some(w => FONT_WORDS.has(w.toLowerCase())), src: toks.slice(fi + 1).join(" ") }); return; }
        if (toks.length && SCALE_WORDS.has(toks[0].toLowerCase())) { const rest = toks.slice(1), font = rest.length > 0 && FONT_WORDS.has(rest[0].toLowerCase()); out.push({ i, text: p.slice(ix + 1).trim(), color, font, scale: rest.slice(font ? 1 : 0).map(colorOfToken) }); return; }
        const tail = toks.slice(Math.max(0, toks.length - 3), toks.length - 1).map(w => w.toLowerCase());   // up to two words before the color
        out.push({ i, text: p.slice(ix + 1).trim(), color, font: tail.some(w => FONT_WORDS.has(w)), tot: tail.some(w => TOT_WORDS.has(w)) });
    });
    return out;
}
/** Swatches offered in the helper (Thai names and the same colors as COLOR_NAMES). */
// ---- Readable colors (WCAG 2.1 relative luminance and contrast) ----
const HEX6 = /^#[0-9A-Fa-f]{6}$/;
function lumOf(h: string): number { const v = [1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16) / 255).map(c => c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4); return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]; }
function contrastOf(a: string, b: string): number { const x = lumOf(a), y = lumOf(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); }
/** Text color for a painted cell: the table black or white, whichever reads better on the fill (soft fills get black, also on a dark theme). Non-hex fills give "" (leave the text as it is). */
export function readableOn(bg: string): string { if (!HEX6.test(bg)) return ""; return contrastOf("#252423", bg) >= contrastOf("#FFFFFF", bg) ? "#252423" : "#FFFFFF"; }
/** A text color that is too faint on the background (contrast below min) is mixed toward the theme text color in 10 % steps until it reads; colors that already read, and non-hex colors, are returned unchanged. */
export function ensureContrast(fg: string, bg: string, toward: string, min = 4.5): string {
    if (!HEX6.test(fg) || !HEX6.test(bg) || !HEX6.test(toward) || contrastOf(fg, bg) >= min) return fg;
    const p = (h: string) => [1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16)), a = p(fg), t = p(toward);
    for (let k = 1; k <= 10; k++) {
        const m = "#" + a.map((x, i) => Math.round(x + (t[i] - x) * k / 10).toString(16).padStart(2, "0")).join("").toUpperCase();
        if (contrastOf(m, bg) >= min) return m;
    }
    return toward;
}
/** Fill to paint for a rule color on the current theme: on a dark theme a palette fill becomes a muted dark tint (its deep tone mixed 35 % into the theme background) so it sits in the theme; other colors are drawn as chosen. */
export function themeFill(bg: string, themeBg: string): string {
    if (!HEX6.test(bg) || !HEX6.test(themeBg) || lumOf(themeBg) >= 0.2) return bg;
    const w = SWATCHES.find(x => x.bg.toUpperCase() === bg.toUpperCase()); if (!w) return bg;
    const p = (h: string) => [1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16)), a = p(w.fg), t = p(themeBg);
    return "#" + a.map((x, i) => Math.round(x * 0.35 + t[i] * 0.65).toString(16).padStart(2, "0")).join("").toUpperCase();
}
/** Color rule palette: six colors, each with a soft fill (black text on it reads at contrast 11 or more) and a deep tone for text (contrast 5.4 or more on white); see tests/cfpalette.test.mjs. */
export const SWATCHES: ReadonlyArray<{ name: string; bg: string; fg: string }> = [
    { name: "Red", bg: "#F9D4D6", fg: "#C4314B" }, { name: "Orange", bg: "#FCE0CF", fg: "#B5450B" }, { name: "Yellow", bg: "#FDF1C2", fg: "#8A6100" },
    { name: "Green", bg: "#D3EFDA", fg: "#107C10" }, { name: "Blue", bg: "#D6E8FA", fg: "#0F6CBD" }, { name: "Gray", bg: "#E6E4E2", fg: "#605E5C" }];
