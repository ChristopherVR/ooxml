// Opens and closes an editor several times and counts the closed ones that garbage collection did
// not free. Used by the ooxml-ui suite and by the pptx binding packages (viewers/pptx), whose Vitest
// projects start their workers with `--expose-gc`.

/** Whether this worker can force a collection. CI always must, so the check cannot lapse there. */
export function canCollect() {
	if (typeof globalThis.gc === 'function') return true;
	const message =
		'Closed editors are not checked: run Vitest with execArgv ["--expose-gc"] to force garbage collection.';
	if (process.env.CI) throw new Error(message);
	console.warn(message);
	return false;
}

const pause = (ms = 20) => new Promise((resolve) => setTimeout(resolve, ms));

/**
 * Runs `openAndClose` `cycles` times and returns how many of the objects it returned (the closed
 * editor) are still alive. Collects until `allowed` or fewer are left, or for about five seconds.
 * @param {() => Promise<object>} openAndClose
 * @param {{ cycles?: number, allowed?: number }} [options]
 */
export async function closedEditorsAlive(openAndClose, { cycles = 4, allowed = 0 } = {}) {
	const closed = [];
	for (let cycle = 0; cycle < cycles; cycle++) {
		closed.push(new WeakRef(await openAndClose()));
		await pause();
	}
	const alive = () => closed.filter((editor) => editor.deref()).length;
	for (let round = 0; round < 50; round++) {
		// A `deref` keeps its target alive until the task ends, so each round collects in a new one.
		await pause(100);
		globalThis.gc();
		await pause(0);
		if (round >= 2 && alive() <= allowed) break;
	}
	return alive();
}
