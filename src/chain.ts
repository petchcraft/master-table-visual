/**
 * Guards against rows of different result sets being mixed when the whole data set is loaded in one go with fetchMoreData(true).
 *
 * Observed behaviour of the Power BI Desktop host:
 *  1. Leaving focus mode: the host delivers a new set whose first segment has 30,000 rows (identical to the start of the previous complete set),
 *     then no further segment arrives for over 350 seconds. Calling fetchMoreData 4, 10 or 16 times gives the same result, and refreshHostData triggers no follow-up update.
 *  2. Applying a bookmark: a pending request of the old set is answered late, and the host appends that segment to whatever set it holds at that moment.
 *     New 30,000 rows + third segment of the old set (rows 59,999 to 85,521) = 55,523 rows. The flags say complete, but 29,999 rows in the middle are missing.
 *
 * Approach: remember the best (last good) set of the same query and compare every incoming set against it.
 *  - Same start, new set incomplete and shorter: the host resent the beginning of the old set. Keep best ("keep").
 *  - Differs at a segment boundary and the appended rows equal best's rows at position K (K = a length seen before): an old segment was appended in the wrong place. Keep best ("keep").
 *  - Differs at boundary K = length of an incomplete best and no row of the new segment exists in best: it is best's next segment delivered on the wrong set. Join it ("fix").
 *  - Anything else is a real data change (other filter refresh, highlight, rows added, deleted or inserted). Use the host data ("host").
 */
// A measure column's identity is one value for the whole column (not per row), so only array fields are joined
export interface ChainCol { values: unknown[]; identity?: unknown; highlights?: unknown[] | null; objects?: unknown; formats?: unknown[]; source?: unknown }
export interface ChainOut<C, V> { cats: C[]; vals: V[]; n: number; complete: boolean; how: "host" | "keep" | "fix" | "acc" }   // acc = the visual accumulates the segments itself, one at a time
interface Best<C, V> { cats: C[]; vals: V[]; n: number; complete: boolean; shape: string }

const PER_ROW = ["values", "identity", "highlights", "objects", "formats"] as const;   // formats = per-row format strings of a dynamic format measure (tableview)

function eq(a: unknown, b: unknown): boolean {
    if (a === b) return true;
    if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
    return typeof a === "number" && typeof b === "number" && a !== a && b !== b;
}
interface Rows { cats: ChainCol[]; vals: ChainCol[] }
function rowEq(A: Rows, i: number, B: Rows, j: number): boolean {
    for (let k = 0; k < A.cats.length; k++) if (!eq(A.cats[k].values[i], B.cats[k].values[j])) return false;
    for (let k = 0; k < A.vals.length; k++) {
        if (!eq(A.vals[k].values[i], B.vals[k].values[j])) return false;
        const ha = A.vals[k].highlights, hb = B.vals[k].highlights;
        if (!!ha !== !!hb || (ha && hb && !eq(ha[i], hb[j]))) return false;
    }
    return true;
}
function firstDiff(A: Rows, B: Rows, from: number, to: number): number { for (let i = from; i < to; i++) if (!rowEq(A, i, B, i)) return i; return -1; }
function rowsEq(A: Rows, i: number, B: Rows, j: number, len: number): boolean { for (let k = 0; k < len; k++) if (!rowEq(A, i + k, B, j + k)) return false; return true; }
function rowKey(S: Rows, i: number): string { return S.cats.map(c => { const v = c.values[i]; return v instanceof Date ? "d" + v.getTime() : typeof v + ":" + String(v); }).join("\u0001"); }

/** New column = rows [0, an) of a followed by rows [from, bn) of b (every per-row array) */
function joinCol<C extends ChainCol>(a: C, an: number, b: C, from: number, bn: number): C {
    const out = { ...b } as C & Record<string, unknown>;
    for (const p of PER_ROW) {
        const x0 = a[p], y0 = b[p], x = Array.isArray(x0) ? x0 : null, y = Array.isArray(y0) ? y0 : null;
        if (!x && !y) continue;
        out[p] = (x ? x.slice(0, an) : new Array(an)).concat(y ? y.slice(from, bn) : new Array(bn - from));
    }
    return out;
}
function cutCol<C extends ChainCol>(c: C, n: number): C {
    const out = { ...c } as C & Record<string, unknown>;
    for (const p of PER_ROW) { const x = c[p]; if (Array.isArray(x) && x.length > n) out[p] = x.slice(0, n); }
    return out;
}

export class ChainGuard<C extends ChainCol = ChainCol, V extends ChainCol = ChainCol> {
    private best: Best<C, V> | null = null;
    private seen = new Set<number>();          // lengths this query's set has had (segment boundaries where a pending request may come back and append)
    private prev: { v0: unknown; n: number } | null = null;
    private memo: { v0: unknown; vr: unknown[]; n: number; seg: boolean; shape: string; out: ChainOut<C, V> } | null = null;

    /** cats, vals = columns from the host; seg = host has more segments; op = operationKind (1 = append); shape = columns in use (a change starts over) */
    feed(cats: C[], vals: V[], seg: boolean, op: number | undefined, shape: string): ChainOut<C, V> {
        const v0 = cats[0].values, n = v0.length, m = this.memo, vr = vals.flatMap(v => [v.values, v.highlights]);   // measure arrays too: a cross-highlight or new values can come with the same category array
        if (m && m.v0 === v0 && m.n === n && m.seg === seg && m.shape === shape && m.vr.length === vr.length && m.vr.every((x, i) => x === vr[i])) return m.out;
        const out = this.decide(cats, vals, n, seg, op, shape);
        this.prev = { v0, n }; this.memo = { v0, vr, n, seg, shape, out };
        return out;
    }

    private decide(cats: C[], vals: V[], n: number, seg: boolean, op: number | undefined, shape: string): ChainOut<C, V> {
        const f = { cats, vals }, host = (): ChainOut<C, V> => ({ cats, vals, n, complete: !seg, how: "host" });
        const b = this.best;
        if (!b || b.shape !== shape) { this.adopt(cats, vals, n, !seg, shape, true); return host(); }
        // Append (op 1) onto the set just seen: the start is unchanged, so check only the added part; a new set is checked from row 0
        const start = op === 1 && this.prev && this.prev.n <= n ? this.prev.n : 0, lim = Math.min(n, b.n);
        const d = start >= lim ? -1 : firstDiff(f, b, start, lim);
        if (d < 0) {
            if (n >= b.n) { this.adopt(cats, vals, n, !seg, shape, false); return host(); }
            if (seg) { this.seen.add(n); return this.keep(cats, vals); }
            this.adopt(cats, vals, n, true, shape, false); return host();   // host says complete but shorter = trailing rows were really deleted
        }
        // Differs at row d: check only when d is a segment boundary (the part just appended, or a length seen before)
        // d = 0 is not a segment boundary: a set that differs from row 0 is a new set (Desktop can send a first update with 0 rows, so 0 enters seen and a re-sorted set would be appended to the old one)
        if (d > 0 && ((d === start && start > 0) || this.seen.has(d))) {
            const len = n - d, Ks = [...this.seen].filter(K => K > d).sort((x, y) => x - y);
            for (const K of Ks) {
                if (K < b.n && K + len <= b.n && rowsEq(f, d, b, K, len)) { this.seen.add(n); return this.keep(cats, vals); }
                if (K === b.n && !b.complete && this.noneIn(f, d, n, b)) {
                    const fc = cats.map((c, k) => joinCol(b.cats[k], b.n, c, d, n)), fv = vals.map((v, k) => joinCol(b.vals[k], b.n, v, d, n)), fn = b.n + len;
                    this.adopt(fc, fv, fn, !seg, shape, false);
                    return { cats: fc, vals: fv, n: fn, complete: !seg, how: "fix" };
                }
            }
        }
        this.adopt(cats, vals, n, !seg, shape, true); return host();
    }

    private keep(cats: C[], vals: V[]): ChainOut<C, V> {
        const b = this.best!;
        // The old set's arrays can be longer than n if the host appends in place later: trim to the confirmed length
        if (b.cats[0].values.length !== b.n) { b.cats = b.cats.map(c => cutCol(c, b.n)); b.vals = b.vals.map(v => cutCol(v, b.n)); }
        // Rows come from best, column metadata from the host's current columns: a renamed field or a changed model format keeps the same rows (same shape) and must still show
        // Compared by what is shown (name, format), not by object: the host builds new metadata objects on every update, and swapping them in each time would rebuild the table for nothing
        const sig = (x: unknown) => { const o = x as { displayName?: unknown; format?: unknown } | null; return o && typeof o === "object" ? String(o.displayName) + "\u0001" + String(o.format) : String(x); };
        const diff = (c: ChainCol, d: ChainCol | undefined) => !!d && sig(c.source) !== sig(d.source);
        const meta = <T extends ChainCol>(old: T[], cur: T[]) => old.some((c, k) => diff(c, cur[k])) ? old.map((c, k) => diff(c, cur[k]) ? { ...c, source: cur[k].source } : c) : old;
        b.cats = meta(b.cats, cats); b.vals = meta(b.vals, vals);
        return { cats: b.cats, vals: b.vals, n: b.n, complete: b.complete, how: "keep" };
    }
    private noneIn(f: Rows, from: number, to: number, b: Best<C, V>): boolean {
        const s = new Set<string>(); for (let i = 0; i < b.n; i++) s.add(rowKey(b, i));
        for (let i = from; i < to; i++) if (s.has(rowKey(f, i))) return false;
        return true;
    }
    private adopt(cats: C[], vals: V[], n: number, complete: boolean, shape: string, reset: boolean) {
        this.best = { cats, vals, n, complete, shape };
        if (reset) this.seen = new Set();
        this.seen.add(n);
    }
}
