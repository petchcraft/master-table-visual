"use strict";
// kit/i18n/slices.ts  builders for Format pane slices that fill in displayNameKey automatically.
// Key rule: card Visual_<object> , slice Visual_<object>_<property> , option ..._<value> , input placeholder ..._placeholder
import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import { loc as LOC } from "./i18n";

export const K = (obj: string, prop?: string): string => (prop ? `Visual_${obj}_${prop}` : `Visual_${obj}`);
export const tog = (o: string, p: string, en: string, value: boolean) => new formattingSettings.ToggleSwitch({ name: p, displayName: en, displayNameKey: K(o, p), value });
export const num = (o: string, p: string, en: string, value: number) => new formattingSettings.NumUpDown({ name: p, displayName: en, displayNameKey: K(o, p), value });
export const col = (o: string, p: string, en: string, hex: string) => new formattingSettings.ColorPicker({ name: p, displayName: en, displayNameKey: K(o, p), value: { value: hex } });
export const txt = (o: string, p: string, en: string, value: string, placeholder: string) =>
    // The service does not translate input placeholders (TextInput has no placeholderKey), so translate them with our own localizer.
    new formattingSettings.TextInput({ name: p, displayName: en, displayNameKey: K(o, p), value, placeholder: LOC(K(o, p) + "_placeholder", placeholder) });
/** dropdown: options are rebuilt every time the model is built (translated with the current localizer); the selected value must be a member of the same items. */
export const dd = (o: string, p: string, en: string, defs: Array<[string, string]>, first = 0) => {
    const items = defs.map(([value, label]) => ({ value, displayName: LOC(K(o, p) + "_" + value, label) }));
    return new formattingSettings.ItemDropdown({ name: p, displayName: en, displayNameKey: K(o, p), items, value: items[first] });
};
