"use strict";

/**
 * Pure logic that matches the ids the host returns (bookmark) to cells on the chart, kept separate so it can be unit tested with node:test.
 * No Power BI API access: visual.ts passes the key and selector of each id (host and ours) as strings, and gets back the cells to treat as selected.
 *
 * Rules:
 *  1 Match by key first (host key equals the key of that row's id).
 *  2 If no key matches, try the selector (some hosts leave the key empty but keep the selector), but only selectors that belong to a single cell in the current data.
 *    Coarse selectors (for example only a group name that repeats every month) are not used, because they would select cells the user did not select.
 *  3 A cell counts as selected when any of its rows matches (cells do not share rows; a cell filtered down to some days is still selected).
 *  4 An empty host set = nothing selected.
 */
export interface HostIdent { key: string | null; sel: string | null; }
export interface RowIdent { cell: string; row: number; key: string | null; sel: string | null; }
export interface MatchResult { cells: Map<string, number[]>; keyHits: number; selHits: number; }

export function matchHostSelection(host: HostIdent[], rows: RowIdent[]): MatchResult {
    const out: MatchResult = { cells: new Map(), keyHits: 0, selHits: 0 };
    if (host.length === 0) return out;
    const keys = new Set<string>(), sels = new Set<string>();
    for (const h of host) {
        if (h.key !== null && h.key !== "") keys.add(h.key);
        if (h.sel !== null && h.sel !== "") sels.add(h.sel);
    }
    const cellsOfSel = new Map<string, Set<string>>();
    for (const r of rows) {
        if (r.sel === null) continue;
        let s = cellsOfSel.get(r.sel);
        if (!s) { s = new Set(); cellsOfSel.set(r.sel, s); }
        s.add(r.cell);
    }
    for (const r of rows) {
        let hit = false;
        if (r.key !== null && keys.has(r.key)) { hit = true; out.keyHits++; }
        else if (r.sel !== null && sels.has(r.sel) && (cellsOfSel.get(r.sel) as Set<string>).size === 1) { hit = true; out.selHits++; }
        if (!hit) continue;
        const l = out.cells.get(r.cell);
        if (l) l.push(r.row); else out.cells.set(r.cell, [r.row]);
    }
    return out;
}

/**
 * What update() should do with the selection the host holds:
 *  skip      host set is empty (the existing path clears selected itself), selection is locked, or the host set equals the one already seen
 *  remember  the set changed only because we just sent it (ownRecent): record its fingerprint, leave the selected cells alone
 *  adopt     a new set from the host (bookmark) while the visual has no selected cells: draw what the host holds
 *  replace   a new set from the host while the visual already has selected cells (for example a bookmark selects another month while an old month is still highlighted)
 *            draw what the host holds only when it matches real cells that differ from the current selection (replaceIsWarranted)
 * A fingerprint different from the last one seen = the host changed its set, so stale ids of other visuals in the old host set are not matched again on every update.
 */
export type HostSync = "skip" | "remember" | "adopt" | "replace";
export function decideHostSync(heldCount: number, selectedCount: number, locked: boolean, sig: string, lastSig: string, ownRecent: boolean): HostSync {
    if (heldCount === 0 || locked || sig === lastSig) return "skip";
    if (ownRecent) return "remember";
    return selectedCount === 0 ? "adopt" : "replace";
}

/** Should the selection follow the host? It must match at least one cell and the matched set must differ from the current selection (no match at all = do not guess, do not clear the user's selection). */
export function replaceIsWarranted(matched: ReadonlySet<string>, selected: ReadonlySet<string>): boolean {
    if (matched.size === 0) return false;
    if (matched.size !== selected.size) return true;
    for (const c of matched) if (!selected.has(c)) return true;
    return false;
}

/** Cap on rows per cell sent as tooltip identities (a daily field has at most 31 rows per cell; more means a very fine field such as seconds). */
export const TIP_ID_CAP = 500;

/**
 * Rows to send as tooltip identities for a cell: Drill through in the Actions bar filters by the ids sent, so they must cover every row of the cell.
 * (Sending only the first row would let a multi-day cell drill to one day.) While locked (data incomplete) = send nothing.
 * Over the cap, send empty rather than the first row, because a partial set would make drill filter wrong silently (empty means no drill target).
 */
export function tooltipRowsFor(rowIndexes: readonly number[], locked: boolean): number[] {
    if (locked || rowIndexes.length === 0 || rowIndexes.length > TIP_ID_CAP) return [];
    return rowIndexes.slice();
}
