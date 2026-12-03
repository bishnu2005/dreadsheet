/**
 * Injected time source (Requirement 1.8). Core modules take a `Clock`
 * parameter and never read the system time themselves; `systemClock` is the
 * only place in `src/core/` that does.
 */

/** Returns the current time as an ISO-8601 string. */
export type Clock = () => string;

export const systemClock: Clock = () => new Date().toISOString();
