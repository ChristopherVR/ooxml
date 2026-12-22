/**
 * @fileoverview "Did the user actually pick a new background?" cache.
 *
 * `PptxSlideMaster.backgroundColor` and friends are *resolved render values*,
 * not authored ones. A default PowerPoint master carries
 * `<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`: a
 * pointer into the theme's `a:bgFillStyleLst`, which the loader flattens to a
 * hex so something can be painted. Every binding then hands the whole
 * `slideMasters` array back to `save()` on every save, edited or not, so a
 * writer that treats "colour is defined" as "colour was chosen" rewrites that
 * `p:bgRef` into a literal `p:bgPr` solid fill on the first save of any deck,
 * and the master stops following its theme forever after.
 *
 * So the loader records the colour it produced per part, and the writer only
 * touches `p:bg` when the incoming colour differs from it. This mirrors
 * {@link module:master-part-element-signature}, which protects the shape tree
 * the same way and for the same reason.
 */
import type { XmlObject } from '../../types';
import { applyBackgroundColorToCSld } from './master-save-helpers';

const backgroundsByRuntime = new WeakMap<object, Map<string, string>>();

/** The authored `p:bg` of each part an edit replaced (`undefined`: it had none). */
const authoredByRuntime = new WeakMap<object, Map<string, unknown>>();

/** Case- and `#`-insensitive comparison key for a background colour. */
function backgroundKey(color: string | undefined): string {
	return color === undefined ? '' : color.trim().replace(/^#/, '').toUpperCase();
}

/** Record the background colour the loader resolved for one template part. */
export function rememberMasterPartBackground(
	runtime: object,
	partPath: string,
	backgroundColor: string | undefined,
): void {
	let byPart = backgroundsByRuntime.get(runtime);
	if (!byPart) {
		byPart = new Map();
		backgroundsByRuntime.set(runtime, byPart);
	}
	byPart.set(partPath, backgroundKey(backgroundColor));
}

/**
 * The background colour the loader resolved for `partPath`, normalised, or
 * `undefined` when the part was never recorded. `''` means the part carried no
 * `<p:bg>` (or none we could resolve), which is distinct from "no record":
 * an unrecorded part has no authored `p:bg` worth protecting, so the writer
 * takes the caller's colour at face value.
 */
export function masterPartLoadedBackground(runtime: object, partPath: string): string | undefined {
	return backgroundsByRuntime.get(runtime)?.get(partPath);
}

/**
 * True when this part's model carries a background colour that differs from
 * the loaded one, i.e. when rewriting the part is worth doing at all. Lets a
 * writer skip re-serializing a part nobody edited.
 */
export function masterPartBackgroundEdited(
	runtime: object,
	part: { path: string; backgroundColor?: string | undefined },
): boolean {
	// A colour written by an earlier save has to go again, also when the part had none.
	if (authoredByRuntime.get(runtime)?.has(part.path)) {
		return true;
	}
	if (part.backgroundColor === undefined) {
		return false;
	}
	const loaded = masterPartLoadedBackground(runtime, part.path);
	return loaded === undefined || loaded !== backgroundKey(part.backgroundColor);
}

/**
 * `runtime` opened the package that `previous` saved. What it loaded for a part with an edited
 * background is that edit, not the original: take over the original, for an undo of the edit.
 */
export function continueMasterPartBackgrounds(previous: object, runtime: object): void {
	const loaded = backgroundsByRuntime.get(runtime);
	for (const [part, background] of authoredByRuntime.get(previous) ?? []) {
		// The part was deleted.
		if (!loaded?.has(part)) continue;
		const original = masterPartLoadedBackground(previous, part);
		if (original === undefined) loaded.delete(part);
		else loaded.set(part, original);
		let authored = authoredByRuntime.get(runtime);
		if (!authored) authoredByRuntime.set(runtime, (authored = new Map()));
		authored.set(part, background);
	}
}

/** Keep the authored `p:bg` of a part whose colour is about to be replaced. */
function keepAuthoredBackground(runtime: object, partPath: string, cSld: XmlObject): void {
	let byPart = authoredByRuntime.get(runtime);
	if (!byPart) {
		byPart = new Map();
		authoredByRuntime.set(runtime, byPart);
	}
	if (!byPart.has(partPath)) byPart.set(partPath, cSld['p:bg']);
}

/**
 * Write a part's background colour. The loaded colour puts the authored `p:bg` back if an earlier
 * save replaced it: an undone edit must not stay in the file, nor cost the part its theme link.
 */
export function writeMasterPartBackground(
	runtime: object,
	part: { path: string; backgroundColor?: string | undefined },
	cSld: XmlObject,
): void {
	const loaded = masterPartLoadedBackground(runtime, part.path);
	const authored = authoredByRuntime.get(runtime);
	// A part made in this session has no loaded colour; there, no colour is how it began.
	const original =
		loaded === undefined
			? part.backgroundColor === undefined
			: loaded === backgroundKey(part.backgroundColor);
	if (original) {
		if (!authored?.has(part.path)) return;
		const background = authored.get(part.path);
		authored.delete(part.path);
		delete cSld['p:bg'];
		if (background !== undefined) {
			// `p:bg` comes first in `p:cSld`.
			const rest = { ...cSld };
			for (const key of Object.keys(cSld)) delete cSld[key];
			Object.assign(cSld, { 'p:bg': background }, rest);
		}
		return;
	}
	if (part.backgroundColor === undefined) return;
	keepAuthoredBackground(runtime, part.path, cSld);
	applyBackgroundColorToCSld(cSld, part.backgroundColor, loaded);
}
