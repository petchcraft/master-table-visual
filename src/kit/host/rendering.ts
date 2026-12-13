"use strict";
// Rendering event helpers shared by the visual.

/**
 * kit/host/rendering.ts  rules for rendering events and fetchMoreData, kept apart from Power BI so they can be tested with a mock.
 * Rule: renderingStarted fires once per update, and must end with exactly one of renderingFinished or renderingFailed.
 */
export interface EventsLike {
    renderingStarted(options: unknown): void;
    renderingFinished(options: unknown): void;
    renderingFailed(options: unknown, reason?: string): void;
}

/** Text of a thrown value that never throws itself (a value without toString, or whose toString throws, would otherwise escape the catch and skip the completion event). */
export function reasonOf(e: unknown): string { try { return String(e); } catch { return "error"; } }

export function runRendering(events: EventsLike, options: unknown, body: () => void): void {
    events.renderingStarted(options);
    let failure: string | null = null;
    try {
        body();
    } catch (e) {
        failure = reasonOf(e);
    }
    if (failure !== null) events.renderingFailed(options, failure);
    else events.renderingFinished(options);
}

/**
 * complete = all data received (no segments left)
 * loading  = segments remain and the host accepted the fetch request (wait for the next update, never draw half the numbers)
 * limit    = segments remain but fetchMoreData returned false (platform cap reached), so the data is incomplete
 */
export type FetchState = "complete" | "loading" | "limit";

export function decideFetch(hasSegmentNow: boolean, fetchMore: (aggregate: boolean) => boolean): FetchState {
    if (!hasSegmentNow) return "complete";
    return fetchMore(true) ? "loading" : "limit";
}

/** Are there segments left (host has not sent all the data)? */
export function hasSegment(dv: { metadata?: { segment?: unknown } } | null | undefined): boolean {
    return !!(dv && dv.metadata && dv.metadata.segment);
}

/**
 * Variant of runRendering for data that arrives in segments: body returns true = all data drawn ; false = still waiting for the next segment.
 * Done = renderingFinished ; failed = renderingFailed ; waiting = fire nothing (renderingStarted already fired) and return "pending" so the caller can arm a stall guard (if the next update never comes, fire renderingFinished yourself so the host does not wait forever).
 */
export function runRenderingUntilComplete(events: EventsLike, options: unknown, body: () => boolean): "finished" | "failed" | "pending" {
    events.renderingStarted(options);
    let done = true, failure: string | null = null;
    try { done = body(); } catch (e) { failure = reasonOf(e); }
    if (failure !== null) { events.renderingFailed(options, failure); return "failed"; }
    if (!done) return "pending";
    events.renderingFinished(options); return "finished";
}
