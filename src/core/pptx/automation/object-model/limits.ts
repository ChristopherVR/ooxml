/** What one script may ask for, so an endless loop or a huge value ends in an error, not a hang. */
export interface ObjectModelLimits {
	/** Queued calls in one batch (up to a `context.sync()`). */
	operations: number;
	/** Characters of one string argument. */
	textLength: number;
	/** Characters of all string arguments of one batch. */
	batchTextLength: number;
	/** Characters of a Base64 presentation passed to `insertSlidesFromBase64`. */
	packageLength: number;
	/** Property values read by one batch. */
	loadedValues: number;
	/** `context.sync()` calls of one `run`. */
	syncs: number;
	/** Undo steps a session keeps (each holds the saved presentation). */
	undoSteps: number;
}

export const DEFAULT_OBJECT_MODEL_LIMITS: Readonly<ObjectModelLimits> = {
	operations: 10_000,
	textLength: 1_000_000,
	batchTextLength: 10_000_000,
	packageLength: 70_000_000,
	loadedValues: 500_000,
	syncs: 1_000,
	undoSteps: 20,
};
