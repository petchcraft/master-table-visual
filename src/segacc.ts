/**
 * Incremental accumulator for fetchMoreData(false) (documented as "Incremental updates mode").
 * Why: in the whole-set mode (fetchMoreData(true)) Power BI caps the combined set at 100 MB (documented). Measured with 10 columns, it stops at 329,990 rows.
 *   In incremental mode the host sends only the new segment and the table keeps the rows itself. The docs state no 100 MB cap for it (how far it goes in Desktop is not proven).
 * Rules per the docs: first segment operationKind = Create (0), later ones = Segment (2); a segment may overlap the last rows of the previous one.
 *   Overlapping rows = lastMergeIndex === undefined ? 0 : lastMergeIndex + 1 (these are skipped).
 * Keeps copies (never references the host's arrays). A new Create or a column change starts counting over.
 * A repeated update with the same array and size (resize, state save) is not appended again.
 */
export interface SegCol { values: unknown[]; identity?: unknown; highlights?: unknown[] | null; objects?: unknown }
const PER_ROW = ["values", "identity", "highlights", "objects"] as const;
const INTERN_MAX = 65536;

export class SegAcc<C extends SegCol = SegCol, V extends SegCol = SegCol> {
    n = 0; segs = 0;
    private cats: C[] = []; private vals: V[] = []; private shape = ""; private lastV0: unknown = null; private lastLen = -1;
    // Per-column string interning: the host sends fresh JSON for every segment, so equal strings arrive as separate objects. More than INTERN_MAX distinct values = stop interning that column (null)
    private ints: (Map<string, string> | null)[] = [];
    internStats(): number[] { return this.ints.map(m => (m ? m.size : -1)); }
    private icol(k: number, a: unknown[], from: number) {
        let m = this.ints[k]; if (m === null) return;
        if (!m) { m = this.ints[k] = new Map(); }
        for (let i = from; i < a.length; i++) {
            const x = a[i]; if (typeof x !== "string") continue;
            const y = m.get(x); if (y !== undefined) { a[i] = y; continue; }
            if (m.size >= INTERN_MAX) { this.ints[k] = null; return; }
            m.set(x, x);
        }
    }

    /** op = operationKind, lmi = lastMergeIndex of this segment, shape = columns in use. Returns the number of rows appended and whether counting started over */
    feed(cats: C[], vals: V[], op: number | undefined, lmi: number | undefined, shape: string): { added: number; reset: boolean } {
        const v0 = cats[0].values, len = v0.length;
        if (v0 === this.lastV0 && len === this.lastLen && shape === this.shape) return { added: 0, reset: false };
        const fresh = op === 0 || shape !== this.shape || this.segs === 0 || (op !== 2 && v0 !== this.lastV0);
        this.lastV0 = v0; this.lastLen = len;
        if (fresh) {
            this.shape = shape; this.segs = 1; this.n = len;
            this.cats = cats.map(c => copyCol(c, 0, len)); this.vals = vals.map(v => copyCol(v, 0, len)); this.ints = [];
            this.cats.forEach((c, k) => this.icol(k, c.values, 0)); this.vals.forEach((v, k) => this.icol(this.cats.length + k, v.values, 0));
            return { added: len, reset: true };
        }
        const from = lmi === undefined || lmi === null ? 0 : Math.min(len, lmi + 1);
        const n0 = this.n;
        cats.forEach((c, k) => { appendCol(this.cats[k], c, from, len); this.icol(k, this.cats[k].values, n0); });
        vals.forEach((v, k) => { appendCol(this.vals[k], v, from, len); this.icol(this.cats.length + k, this.vals[k].values, n0); });
        this.segs++; this.n += len - from;
        return { added: len - from, reset: false };
    }
    view(): { cats: C[]; vals: V[]; n: number } { return { cats: this.cats, vals: this.vals, n: this.n }; }
    clear() { this.ints = []; this.cats = []; this.vals = []; this.n = 0; this.segs = 0; this.shape = ""; this.lastV0 = null; this.lastLen = -1; }
}

function copyCol<C extends SegCol>(c: C, from: number, to: number): C {
    const out = { ...c } as C & Record<string, unknown>;
    for (const p of PER_ROW) { const x = c[p]; if (Array.isArray(x)) out[p] = x.slice(from, to); }
    return out;
}
function appendCol<C extends SegCol>(acc: C, c: C, from: number, to: number) {
    const a = acc as C & Record<string, unknown>, prev = acc.values.length;   // length before appending (measured before values is extended)
    for (const p of PER_ROW) {
        const x = c[p]; if (!Array.isArray(x)) continue;
        let dst = a[p] as unknown[] | undefined;
        if (!Array.isArray(dst)) { dst = []; a[p] = dst; }
        if (dst.length < prev) dst.length = prev;   // earlier segments lacked this field (e.g. highlights just appeared): pad with empty slots to the previous length first
        for (let i = from; i < to; i++) dst.push(x[i]);
    }
}
