"use strict";
// High contrast color helper.
// Status is shown with icons and words, so no shape markers are needed.

export interface HcPalette { fg: string; bg: string; sel: string }

/**
 * Reads system colors from host.colorPalette (see Microsoft docs: high-contrast-support): when isHighContrast is true, uses foreground, background and foregroundSelected.
 * Returns null = draw normally: not high contrast, no palette, foreground or background missing or not a color string (avoids black on black), or a getter throws.
 * Missing foregroundSelected falls back to foreground. Pure function with no DOM access, so it can be unit tested.
 */
export function hcPalette(p: unknown): HcPalette | null {
    try {
        const q = p as { isHighContrast?: boolean; foreground?: { value?: unknown }; background?: { value?: unknown }; foregroundSelected?: { value?: unknown } } | null | undefined;
        if (!q || q.isHighContrast !== true) return null;
        const fg = q.foreground && q.foreground.value, bg = q.background && q.background.value;
        if (typeof fg !== "string" || fg === "" || typeof bg !== "string" || bg === "") return null;
        const sel = q.foregroundSelected && q.foregroundSelected.value;
        return { fg, bg, sel: typeof sel === "string" && sel !== "" ? sel : fg };
    } catch (e) {
        return null;
    }
}
