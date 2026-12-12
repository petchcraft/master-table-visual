"use strict";
// Style presets (like the Style presets card of the Power BI table). A preset fills only the look properties the report author
// has not set in the Format pane; anything the author set always wins. "default" is the look the visual had before presets, so old reports do not change.

export type PresetKey = "default" | "minimal" | "alternating";
export interface PresetLook { fontSize: number; rowHeight: number; gridLines: boolean; gridColor: string; headerBg: string; headerFg: string; bold: boolean; bodyFg: string; zebra: boolean; zebraColor: string; }

export const PRESET_KEYS: PresetKey[] = ["default", "minimal", "alternating"];
const BASE: PresetLook = { fontSize: 12, rowHeight: 26, gridLines: true, gridColor: "#F3F2F1", headerBg: "#FFFFFF", headerFg: "#5F5B57", bold: true, bodyFg: "#252423", zebra: false, zebraColor: "#FAF9F8" };
// Three presets, light and thin: header text in the house header gray, black numbers, no dark fills. Colors that would fight a
// dark report theme (zebra, header text) stay the same in every preset so the theme can mix them; presets change lines and spacing.
export const PRESETS: Record<PresetKey, PresetLook> = {
    default: BASE,                                                   // general use and large data: thin row lines, compact rows
    minimal: { ...BASE, gridLines: false, rowHeight: 30 },           // short tables: no row lines, more air between rows
    alternating: { ...BASE, gridLines: false, zebra: true, rowHeight: 28 },   // wide tables: faint banding guides the eye along a row
};

/** Look property -> [Format pane object, property] it comes from. */
export const PRESET_PROPS: Array<[keyof PresetLook, string, string]> = [
    ["fontSize", "grid", "fontSize"], ["rowHeight", "grid", "rowHeight"], ["gridLines", "grid", "gridLines"], ["gridColor", "grid", "gridColor"],
    ["headerBg", "header", "background"], ["headerFg", "header", "fontColor"], ["bold", "header", "bold"],
    ["bodyFg", "rows", "fontColor"], ["zebra", "rows", "zebra"], ["zebraColor", "rows", "zebraColor"],
];

type Objs = Record<string, Record<string, unknown> | undefined> | undefined;
/** Did the author set this property in the Format pane (false and 0 count as set)? */
export function userSet(objs: Objs, o: string, p: string): boolean { const x = objs && objs[o]; return !!x && x[p] !== undefined && x[p] !== null; }
export function presetKeyOf(objs: Objs): PresetKey { const v = objs && objs.style && objs.style.preset; return typeof v === "string" && (PRESET_KEYS as string[]).includes(v) ? v as PresetKey : "default"; }
/** Returns the look with every property the author did not set replaced by the preset's value. */
export function applyPreset<T extends PresetLook>(look: T, objs: Objs): T {
    const p = PRESETS[presetKeyOf(objs)], out = { ...look } as T;
    for (const [k, o, prop] of PRESET_PROPS) if (!userSet(objs, o, prop)) (out as PresetLook)[k] = p[k] as never;
    out.rowHeight = Math.max(out.rowHeight, out.fontSize + 8);
    return out;
}
/** Does the chosen preset change this property from the default? Such values beat the report theme, like a value the author set. */
export function presetOwns(objs: Objs, o: string, p: string): boolean {
    const key = presetKeyOf(objs); if (key === "default") return false;
    const e = PRESET_PROPS.find(x => x[1] === o && x[2] === p); return !!e && PRESETS[key][e[0]] !== BASE[e[0]];
}
/** Strength (percent of text color mixed into the background) of the structural lines: header bottom, total top, frozen column edge. */
export function lineMix(objs: Objs): number { return presetKeyOf(objs) === "default" ? 16 : 11; }
