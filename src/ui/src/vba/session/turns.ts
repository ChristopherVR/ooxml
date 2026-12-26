// Files are written between macros, never from the middle of one.

/** What runs the macros of one document (`ProductVba`), or of several that share their turns. */
export interface MacroRuns {
	/** Until the macro or handler that runs has ended; undefined when none does. */
	whenIdle(): Promise<void> | undefined;
	/** How many runs have started. */
	readonly runs: number;
}

/**
 * Until no macro runs; undefined when none does. Ask again right before a write: whatever waited too
 * may have started one.
 */
export function macrosIdle(macros: Pick<MacroRuns, 'whenIdle'>): Promise<void> | undefined {
	return macros.whenIdle()?.then(() => macrosIdle(macros));
}

/**
 * What `write` makes once no macro runs, and again when one ran meanwhile. `write` reads the document
 * itself, so that it finds what the macro left. `resumed` is called before going on after a macro
 * and throws when the document was replaced. A macro ends by itself, at its time limit or with its
 * file, so this ends too. Without a macro `write` starts at once, within the call.
 *
 * Never await this from a macro: it would wait for itself.
 */
export async function writeBetweenMacros<T>(
	macros: MacroRuns | undefined,
	write: () => T | Promise<T>,
	resumed: () => void,
): Promise<T> {
	for (;;) {
		// Ask again after each wait: whatever waited too may have started one.
		for (let running = macros?.whenIdle(); running; running = macros?.whenIdle()) {
			await running;
			resumed();
		}
		const before = macros?.runs;
		const written = await write();
		if (macros?.runs === before) return written;
		resumed();
	}
}
