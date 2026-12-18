/** Whether this worker can force a collection; throws in CI when it cannot. */
export function canCollect(): boolean;

/** Opens and closes an editor `cycles` times and returns how many closed ones are still alive. */
export function closedEditorsAlive(
	openAndClose: () => Promise<object>,
	options?: { cycles?: number; allowed?: number },
): Promise<number>;
