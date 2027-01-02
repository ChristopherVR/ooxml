// Copied drawings that only their markup describes (a box with a shadow, a group with a picture,
// SmartArt) for a document they do not come from: a save of them alone tells what they bring
// (`#carried-drawings`). Loaded with the first copy.
import { loadDocx, type Block, type InlineImage } from 'ooxml-core/docx';
import {
	drawingCopy,
	drawingTexts,
	inlineNodeRun,
	isKeptDrawing,
	isRepeatable,
	loadCarriedDrawings,
	type CarriedCopy,
	type CarriedDrawing,
	type DrawingCopyOptions,
} from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { newToken, type CopiedDrawing, type CopiedParts } from './copied-parts';

/** Saves a document with these drawings of the open one, each in a paragraph, and nothing else. */
export type WriteDrawings = (drawings: readonly InlineImage[]) => Promise<Uint8Array>;

/** More drawings than these are not prepared, nor taken from another window. */
export const MAX_CARRIED = 100;

/** What was made of a drawing in the text, until it is changed; no drawing when it cannot be copied. */
const made = new WeakMap<Node, { ready: Promise<unknown>; drawing?: CarriedDrawing | undefined }>();

/** What has been made of `drawing` by now. */
export const carriedNow = ({ carried, node }: CopiedDrawing): CarriedDrawing | undefined =>
	carried ?? (node && made.get(node)?.drawing);

/** The drawing that `node` is when a copy of it needs the markup of its file. */
function keptIn(node: Node): InlineImage | undefined {
	const image = inlineNodeRun(node)?.image;
	return image && isKeptDrawing(image) && !drawingCopy(image, '', { picture: (held) => held })
		? image
		: undefined;
}

async function carry(images: readonly InlineImage[], write: WriteDrawings) {
	const { carryDrawings } = await loadCarriedDrawings();
	try {
		return await carryDrawings(await write(images), newToken, loadDocx);
	} catch (error) {
		if (images.length === 1) throw error;
		// One that cannot be saved does not take the others with it.
		const found: (CarriedDrawing | undefined)[] = [];
		for (const image of images)
			found.push(
				await write([image])
					.then((file) => carryDrawings(file, newToken, loadDocx))
					.then(
						([drawing]) => drawing,
						() => undefined,
					),
			);
		return found;
	}
}

/** Prepares the drawings among `nodes`, all with one save. */
export function carryNodes(nodes: readonly Node[], write: WriteDrawings): void {
	const fresh = nodes
		.flatMap((node) => {
			const image = made.has(node) ? undefined : keptIn(node);
			return image ? [{ node, image }] : [];
		})
		.slice(0, MAX_CARRIED);
	if (!fresh.length) return;
	const all = carry(
		fresh.map(({ image }) => image),
		write,
	);
	for (const [index, { node }] of fresh.entries()) {
		const entry: { ready: Promise<unknown>; drawing?: CarriedDrawing | undefined } = {
			ready: all.then(
				(found) => (entry.drawing = found[index]),
				// Offline, or a document that cannot be saved now: the next copy tries again.
				() => made.delete(node),
			),
		};
		made.set(node, entry);
	}
}

/** Gives each copied drawing of `parts` what was made of it. */
export async function carryParts({ drawings }: CopiedParts, write: WriteDrawings): Promise<void> {
	const all = [...drawings.values()];
	carryNodes(
		all.flatMap(({ node }) => node ?? []),
		write,
	);
	await Promise.all(
		all.map(async (drawing) => {
			await (drawing.node && made.get(drawing.node)?.ready);
			const carried = carriedNow(drawing);
			if (carried) drawing.carried = carried;
		}),
	);
}

/** Whether a paste into the document `source` needs a drawing of `parts` as `carryParts` makes it. */
export const needsCarry = ({ drawings }: CopiedParts, source: object): boolean =>
	[...drawings.values()].some(
		({ node, image, source: from }) =>
			node && !(from === source && isRepeatable(image)) && keptIn(node),
	);

const BOX: InlineImage = {
	...{ relId: '', partName: '', contentType: '', widthPx: 1, heightPx: 1 },
	unsupported: 'Shape',
	shape: { preset: 'rect', editable: true },
};

/** The text of one box of a drawing, copied like that of a shape the editor writes itself. */
export function boxText(
	blocks: Block[],
	prefix: string,
	options: DrawingCopyOptions,
): Block[] | undefined {
	if (!blocks.length) return [];
	return drawingCopy({ ...BOX, textBoxContent: { blocks } }, prefix, options)?.textBoxContent
		?.blocks;
}

/** {@link boxText} of every box of `image`, in the order `CarriedDrawing.withTexts` takes them. */
export function boxTexts(
	image: InlineImage,
	prefix: string,
	options: DrawingCopyOptions,
): Block[][] | undefined {
	const texts = drawingTexts(image).map((blocks, at) =>
		boxText(blocks, `${prefix}${at}-`, options),
	);
	return texts.every((text) => text !== undefined) ? texts : undefined;
}

/** A new drawing like `drawing`, for any document; undefined when there is no whole copy of it. */
export const carriedCopy = (
	{ image, carried }: CopiedDrawing,
	options: DrawingCopyOptions,
): CarriedCopy | undefined =>
	carried?.copy(image, newToken(), (blocks) => boxText(blocks, `paste-${newToken()}-`, options));
