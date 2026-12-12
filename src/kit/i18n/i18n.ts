"use strict";

/**
 * kit/i18n/i18n.ts  localizer for text the visual draws itself (on-screen text, button labels, tooltips).
 * Uses the same localizer as the Format pane (host.createLocalizationManager), so it follows the Power BI language automatically.
 *
 * Rules enforced by tests:
 *  - Text drawn on screen must go through T("Msg_...", "default text", ...values) or loc("key", "default text") only.
 *    The default text must be a single-line " ... " string literal; use {0} {1} for inserted values.
 *  - No localizer or key not found = the default text.
 */
export type Localizer = (key: string, en: string) => string;
let LOC: Localizer = (_key, en) => en;
export function setLocalizer(fn: Localizer | null): void { LOC = fn || ((_key, en) => en); }

/** Text for a key (no localizer or key not found = the default text). */
export function loc(key: string, en: string): string { return LOC(key, en); }

/** Text for a key with {0} {1} ... replaced by values (single pass, so values containing {n} are not replaced again). */
export function T(key: string, en: string, ...args: Array<string | number>): string {
    return LOC(key, en).replace(/\{(\d+)\}/g, (m, i: string) => (Number(i) < args.length ? String(args[Number(i)]) : m));
}

/** Does the text contain Thai characters? */
export const HAS_THAI = /[฀-๿]/;

export interface LocalizationManagerLike { getDisplayName(key: string): string }

/** Creates a localization manager without throwing (older hosts have none = null), sets the localizer, and returns lm for new FormattingSettingsService(lm). */
export function initLocalization(host: { createLocalizationManager?: () => LocalizationManagerLike }): LocalizationManagerLike | null {
    let lm: LocalizationManagerLike | null = null;
    try { if (typeof host.createLocalizationManager === "function") lm = host.createLocalizationManager(); } catch (e) { lm = null; }
    const mgr = lm;
    setLocalizer(mgr ? (key, en) => { try { const v = mgr.getDisplayName(key); return v && v !== key ? v : en; } catch (e) { return en; } } : null);
    return mgr;
}
