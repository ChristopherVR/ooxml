/**
 * The parts of a diagram as its model was read from them.
 *
 * The model says what changed since it was read: its marks (`layoutDirty`, `drawingDirty`) stay set
 * after a save, and Undo brings back a model without them. So a save has to start from the parts
 * the model was read from. Starting from what an earlier save (an autosave, a recovery copy) wrote
 * would keep the layout and the drawing of a change that was undone since.
 *
 * @module smartart-part-sources
 */
import type JSZip from 'jszip';

interface WrittenPart {
	/** The part when the model was read; `undefined` when the package had none. */
	source: string | undefined;
	/** What the last save left there. A part something else changed since is not put back. */
	written: string | undefined;
}

/** Per package, then per data part: the parts a save changed. */
const packages = new WeakMap<JSZip, Map<string, Map<string, WrittenPart>>>();

const read = async (zip: JSZip, path: string): Promise<string | undefined> =>
	zip.file(path)?.async('string');

/**
 * Puts the parts `paths` of the diagram with the data part `dataPath` back to what its model was
 * read from. Call the returned function when the diagram is written, so the next save can.
 */
export async function restoreSmartArtParts(
	zip: JSZip,
	dataPath: string,
	paths: readonly string[],
): Promise<() => Promise<void>> {
	const diagrams = packages.get(zip) ?? new Map<string, Map<string, WrittenPart>>();
	packages.set(zip, diagrams);
	const earlier = diagrams.get(dataPath);
	const sources = new Map<string, string | undefined>();
	for (const path of new Set(paths)) {
		const now = await read(zip, path);
		const known = earlier?.get(path);
		if (!known || known.written !== now) {
			sources.set(path, now);
			continue;
		}
		sources.set(path, known.source);
		if (known.source === undefined) zip.remove(path);
		else zip.file(path, known.source);
	}
	return async () => {
		const changed = new Map<string, WrittenPart>();
		for (const [path, source] of sources) {
			const written = await read(zip, path);
			if (written !== source) changed.set(path, { source, written });
		}
		if (changed.size > 0) diagrams.set(dataPath, changed);
		else diagrams.delete(dataPath);
	};
}

/** A model was read from the parts as they are now, so they are its source from here on. */
export function forgetSmartArtPartSources(zip: JSZip, dataPath: string): void {
	packages.get(zip)?.delete(dataPath);
}
