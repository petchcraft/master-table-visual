"use strict";

/**
 * selhost.ts: pure logic that mirrors a selection held by the host (bookmark, click on another visual) onto the timeline rows. Kept separate so it can be tested with node.
 * It imports no Power BI runtime: visual.ts passes ids in as unknown. The matcher (key first, then row-specific selector) lives in kit/selection/hostMatch.ts.
 * One data row = one cell, so the row index is used as the cell key.
 */
import { HostIdent, RowIdent, matchHostSelection } from "./kit/selection/hostMatch";

function txt(f: () => unknown): string | null {
    try { const v = f(); return v === undefined || v === null || v === "" ? null : String(v); } catch (e) { return null; }
}

/** Key of one id (null when it throws or is empty). Computes only the key and never touches the selector, which is the expensive part of identOf */
export function keyOf(id: unknown): string | null {
    const o = id as { getKey?: () => unknown };
    return txt(() => (typeof o.getKey === "function" ? o.getKey() : null));
}

/** Selector (JSON) of one id (null when it throws or is empty; the selector "null" counts as empty) */
export function selOf(id: unknown): string | null {
    const o = id as { getSelector?: () => unknown };
    const sel = txt(() => JSON.stringify(typeof o.getSelector === "function" ? o.getSelector() ?? null : null));
    return sel === "null" ? null : sel;
}

/** Key and selector (JSON) of one id, each null when it throws or is empty (the selector "null" counts as empty) */
export function identOf(id: unknown): HostIdent {
    return { key: keyOf(id), sel: selOf(id) };
}

/** Fingerprint of an id set (count + first and last key), used to tell whether the set the host holds has changed since it was last handled */
export function idsSig(ids: ReadonlyArray<unknown>): string {
    const k = (x: unknown): string => { const i = x === undefined ? null : identOf(x); return i && i.key !== null ? i.key : ""; };
    return `${ids.length}|${k(ids[0])}|${k(ids[ids.length - 1])}`;
}

export interface HostRows { rows: Set<number>; keyHits: number; selHits: number }

/** Matches the ids the host holds against every data row (idOf returns the id of that row in the current data) and returns the row indexes treated as selected. An empty host set = nothing selected */
export function rowsFromHost(ids: ReadonlyArray<unknown>, rowCount: number, idOf: (row: number) => unknown): HostRows {
    const out: HostRows = { rows: new Set<number>(), keyHits: 0, selHits: 0 };
    if (ids.length === 0) return out;
    const host = ids.map(identOf);
    const rows: RowIdent[] = [];
    for (let r = 0; r < rowCount; r++) {
        const i = identOf(idOf(r));
        rows.push({ cell: String(r), row: r, key: i.key, sel: i.sel });
    }
    const m = matchHostSelection(host, rows);
    out.keyHits = m.keyHits;
    out.selHits = m.selHits;
    m.cells.forEach((rs) => { for (const r of rs) out.rows.add(r); });
    return out;
}

/** Row index set as a string set (the kit's replaceIsWarranted compares cell strings) */
export function asCells(rows: ReadonlySet<number>): Set<string> {
    const out = new Set<string>();
    rows.forEach((r) => out.add(String(r)));
    return out;
}

/** Row to pass as the id for the host's context menu: a single data row = that row; several rows (a group row) = null (empty id, so a wrong filter is never applied silently) */
export function contextRow(rows: ReadonlyArray<number>): number | null {
    return rows.length === 1 ? rows[0] : null;
}

/** Diagnostic line for the matching result (can be switched on in the Format pane), for report authors only */
export function diagLine(via: string, mode: string, applied: boolean, ids: number, matched: number, keyHits: number, selHits: number, before: number, firstKey: string): string {
    return `Host selection: via=${via} mode=${mode} applied=${applied} ids=${ids} matched rows=${matched} by key=${keyHits} by selector=${selHits} selected before=${before} firstKey=${firstKey}`;   // i18n-exempt: diagnostic line for report authors
}

/** Diagnostic line for the selection state at each update (can be switched on in the Format pane), for report authors only. After a theme change update=1 means the host created a new visual; held = number of ids the host holds; matched = rows matched last time */
export function selStateLine(update: number, noData: number, held: number, heldKey0: string, heldSel0: string, rowKey0: string, selected: number, matched: number, act: string, known: boolean): string {
    return `Selection state: update=${update} noData=${noData} held=${held} heldKey0=${heldKey0} heldSel0=${heldSel0} rowKey0=${rowKey0} selected=${selected} matched=${matched} act=${act} armed=${known ? 0 : 1}`;   // i18n-exempt: diagnostic line for report authors
}

/**
 * Row index for matching the ids the host holds: built lazily on first use and kept until the data changes.
 * keyMap uses the key only (no row selector is computed); selMap is built only when a host id has no key match and has a selector.
 * Same result as the earlier approach: key first, selector only if the key is not found; duplicate keys = the last row wins.
 */
export class RowIndex {
    private byKey: Map<string, number> | null = null;
    private bySel: Map<string, number> | null = null;
    constructor(private readonly n: number, private readonly idAt: (row: number) => unknown) {}
    private keys(): Map<string, number> {
        if (!this.byKey) { const m = new Map<string, number>(); for (let r = 0; r < this.n; r++) { const k = keyOf(this.idAt(r)); if (k !== null) m.set(k, r); } this.byKey = m; }
        return this.byKey;
    }
    private sels(): Map<string, number> {
        if (!this.bySel) { const m = new Map<string, number>(); for (let r = 0; r < this.n; r++) { const s = selOf(this.idAt(r)); if (s !== null) m.set(s, r); } this.bySel = m; }
        return this.bySel;
    }
    /** Row of one id the host holds (undefined when not found) */
    lookup(id: unknown): number | undefined {
        const k = keyOf(id);
        let r = k !== null ? this.keys().get(k) : undefined;
        if (r === undefined) { const s = selOf(id); if (s !== null) r = this.sels().get(s); }
        return r;
    }
}

/** Set the visual sent to the host itself (a replacing select): the key of each id and its row; gen = data generation at the time of sending */
/** groups (if present) = every row an id covers, used when the id has fewer columns than the full row (one id covers several rows) */
export interface OwnSel { rowByKey: Map<string, number>; gen: number; groups?: Map<string, number[]> }

/** Records the set just sent: ids[i] is the id of row rows[i]. An id without a key cannot be recorded (returns null, so the normal matching path is used). Duplicate keys: the higher row index wins, as in keyMap */
export function recordOwn(ids: ReadonlyArray<unknown>, rows: ReadonlyArray<number>, gen: number): OwnSel | null {
    const m = new Map<string, number>();
    for (let i = 0; i < ids.length; i++) {
        const k = keyOf(ids[i]); if (k === null) return null;
        const cur = m.get(k); if (cur === undefined || rows[i] > cur) m.set(k, rows[i]);
    }
    return { rowByKey: m, gen };
}

/** Records the set just sent when one id covers several rows: ids[i] covers the rows in groups[i]. An id without a key = null; duplicate keys = the rows of all of them are merged */
export function recordOwnGroups(ids: ReadonlyArray<unknown>, groups: ReadonlyArray<ReadonlyArray<number>>, gen: number): OwnSel | null {
    const m = new Map<string, number>(), g = new Map<string, number[]>();
    for (let i = 0; i < ids.length; i++) {
        const k = keyOf(ids[i]); if (k === null) return null;
        const cur = g.get(k); if (cur) cur.push(...groups[i]); else g.set(k, groups[i].slice());
        let mx = m.get(k) ?? -1; for (const r of groups[i]) if (r > mx) mx = r; m.set(k, mx);
    }
    return { rowByKey: m, gen, groups: g };
}

/**
 * Rows treated as selected, from the ids the host currently holds (held).
 *  own   every held id has a key in the set we sent ourselves and the data is still the same generation (equal gen): answer from the record, no scan over all rows
 *  index otherwise: match through the row index (built lazily, key only first)
 */
export function hostRows(held: ReadonlyArray<unknown>, own: OwnSel | null, gen: number, index: RowIndex): { rows: Set<number>; via: "empty" | "own" | "index" } {
    const out = new Set<number>();
    if (held.length === 0) return { rows: out, via: "empty" };
    if (own && own.gen === gen) {
        let hit = true;
        for (const id of held) {
            const k = keyOf(id); const r = k !== null ? own.rowByKey.get(k) : undefined; if (r === undefined) { hit = false; break; }
            const gs = own.groups && k !== null ? own.groups.get(k) : undefined;
            if (gs) for (const x of gs) out.add(x); else out.add(r);
        }
        if (hit) return { rows: out, via: "own" };
        out.clear();
    }
    for (const id of held) { const r = index.lookup(id); if (r !== undefined) out.add(r); }
    return { rows: out, via: "index" };
}
