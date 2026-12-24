/** What one script may ask for, so an endless loop or a huge value ends in an error, not a hang. */
export interface ObjectModelLimits {
	/** Queued calls in one batch (up to a `context.sync()`). */
	operations: number;
	/** Characters of one string argument. */
	textLength: number;
	/** Characters of all string arguments of one batch, apart from Base64 presentations. */
	batchTextLength: number;
	/** Characters of a Base64 presentation passed to `insertSlidesFromBase64` or made by `exportAsBase64`. */
	packageLength: number;
	/** Characters of all Base64 presentations passed in by one batch, and of all it exports. */
	batchPackageLength: number;
	/** Table cells one batch creates. */
	createdCells: number;
	/** Times one batch saves a file, as the id of a new slide, inserting slides and an export do. */
	saves: number;
	/** Property values read by one batch; each cell of a table's `values` is one. */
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
	batchPackageLength: 140_000_000,
	createdCells: 100_000,
	saves: 500,
	loadedValues: 500_000,
	syncs: 1_000,
	undoSteps: 20,
};
