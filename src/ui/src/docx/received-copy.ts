// Reads what another window copied (`copied-transfer.ts`). Any page can put such text on the
// clipboard, so nothing in it is trusted: it is bounded, checked like a co-author's data, names no
// file, relationship or picture address, and must save before any of it is used.
import {
	createDocument,
	loadDocx,
	saveDocx,
	type Block,
	type Comment,
	type DocumentModel,
	type NumberingCatalog,
	type PendingMediaPart,
	type StyleCatalogs,
} from 'ooxml-core/docx';
import {
	drawingCopy,
	loadCarriedDrawings,
	parseClipboardData,
	restoreNoteParts,
	type CutRanges,
} from 'ooxml-core/docx/ui';
import { decodeBase64 } from 'ooxml-core/digest';
import { newToken, type CopiedDrawing, type CopiedParts } from './copied-parts';
import { carriedCopy, MAX_CARRIED } from './drawing-carry';
import { modelToDoc } from './model-adapter';
import { schema } from './schema';
import { soundSettings } from './shared-settings';
import {
	isFields,
	isText,
	listOf,
	MAX_CARRIED_BYTES,
	MAX_LENGTH,
	plain,
	selfContained,
	VERSION,
	type Fields,
} from './transfer-data';

function readComments(value: unknown): Comment[] {
	const comments = new Map<string, Comment>();
	for (const each of listOf(value).flatMap(readComment)) comments.set(each.id, each);
	// Two with one id, or replies to each other, make a document that cannot be saved.
	return [...comments.values()].map(({ parentId, ...each }) => {
		const parent = parentId !== undefined && comments.get(parentId);
		return parent && parent.parentId === undefined ? { ...each, parentId: parent.id } : each;
	});
}

function readComment(each: unknown): Comment[] {
	if (!isFields(each)) return [];
	const { id, author, text, initials, date, resolved, parentId } = each;
	if (![id, author, text].every(isText)) return [];
	return [
		{
			id: id as string,
			author: author as string,
			text: text as string,
			...(isText(initials) && { initials }),
			...(isText(date) && !Number.isNaN(Date.parse(date)) && { date }),
			...(typeof resolved === 'boolean' && { resolved }),
			...(isText(parentId) && { parentId }),
		},
	];
}

/** The bookmarks, each with a start and an end in the text. */
function readRanges(value: unknown): CutRanges | null {
	if (!isFields(value)) return null;
	const { size, inText, anchors } = value;
	const isPlace = (at: unknown, last: number): at is number =>
		Number.isSafeInteger(at) && Number(at) >= 0 && Number(at) <= last;
	if (!isPlace(size, Number.MAX_SAFE_INTEGER)) return null;
	const found = new Map<string, Partial<Record<'start' | 'end', CutRanges['anchors'][number]>>>();
	for (const each of listOf(anchors)) {
		if (!isFields(each)) continue;
		const { name, edge, pos, block, colFirst, colLast } = each;
		if (!isText(name) || !name || name.length > 255 || !isPlace(pos, size)) continue;
		if (edge !== 'start' && edge !== 'end') continue;
		const range = found.get(name) ?? {};
		range[edge] = {
			...{ name, edge, pos, offset: 0 },
			...(block === true && { block }),
			...(isPlace(colFirst, 1000) && { colFirst }),
			...(isPlace(colLast, 1000) && { colLast }),
		};
		found.set(name, range);
	}
	const whole = [...found.values()].flatMap(({ start, end }) =>
		start && end && start.pos <= end.pos ? [start, end] : [],
	);
	return whole.length ? { size, inText: inText === true, anchors: whole } : null;
}

/** `lists` of notes as a co-author's are read. */
const checkedNotes = (lists: unknown) => restoreNoteParts(JSON.stringify(lists), {});

/** The drawings that came as small documents, each held to the rules of one that is copied here. */
async function readCarried(
	value: unknown,
	pictures: ReadonlyMap<string, string>,
	into: Map<string, CopiedDrawing>,
): Promise<void> {
	const all = listOf(value).slice(0, MAX_CARRIED);
	if (!all.length) return;
	const { Allowance, carryDrawings } = await loadCarriedDrawings();
	const allowance = new Allowance(true);
	let total = 0;
	for (const each of all) {
		const [token, base64, texts] = listOf(each);
		if (!isText(token) || !isText(base64)) continue;
		const file = decodeBase64(base64);
		total += file?.length ?? 0;
		if (!file || total > MAX_CARRIED_BYTES) continue;
		const [carried] = await carryDrawings(file, newToken, loadDocx, allowance).catch(() => []);
		const read = listOf(selfContained(texts)).map((blocks) => textOf(listOf(blocks)));
		const image = carried?.withTexts(read);
		if (image) into.set(token, { image, pictures, carried: carried! });
	}
}

/** The text of a box as that of a note is read; one without any has no paragraphs. */
const textOf = (blocks: readonly unknown[]): readonly Block[] =>
	blocks.length
		? (checkedNotes({ footnotes: [{ id: '1', blocks }] }).footnotes?.[0]?.blocks ?? [])
		: [];

/** Makes sure that all of it can be shown and written: a document that cannot be saved is lost. */
async function assertUsable(
	model: DocumentModel,
	drawings: ReadonlyMap<string, CopiedDrawing>,
	images: ReadonlyMap<string, Uint8Array>,
): Promise<void> {
	const media = new Map<string, PendingMediaPart>(
		[...images].map(([mark, bytes]) => [mark, { bytes, contentType: 'image/png' }]),
	);
	const blocks: Block[] = [...drawings.values()].map((drawing, at) => {
		const copy = drawing.carried && carriedCopy(drawing, { picture: (picture) => picture });
		if (drawing.carried && !copy) throw new Error('Not a whole drawing');
		for (const [name, part] of copy?.media ?? []) media.set(name, part);
		const image = copy?.image ?? drawing.image;
		return { type: 'paragraph', id: `drawing-${at}`, runs: [{ text: '', image }] };
	});
	for (const kind of ['footnote', 'endnote'] as const)
		blocks.push({
			type: 'paragraph',
			id: kind,
			runs: (model[`${kind}s`] ?? []).map(({ id }) => ({
				text: '',
				noteReference: { kind, id },
			})),
		});
	for (const { id, abstractNumId } of Object.values(model.numberingCatalog?.nums ?? {}))
		for (const level of Object.keys(model.numberingCatalog!.abstractNums[abstractNumId]!.levels))
			blocks.push({
				type: 'paragraph',
				id: `list-${id}-${level}`,
				runs: [{ text: '' }],
				numbering: { numId: Number(id), level: Number(level) },
			});
	const notes = [...(model.footnotes ?? []), ...(model.endnotes ?? [])];
	modelToDoc({ ...model, blocks: [...blocks, ...notes.flatMap((note) => note.blocks)] });
	await saveDocx({ ...model, blocks }, media);
}

/** Clipboard events supply text and the async API a blob. Both need the same checks. */
export async function readCopy(input: string | Blob): Promise<CopiedParts | undefined> {
	try {
		// One UTF-16 code unit takes at most three bytes of UTF-8.
		if (typeof input !== 'string' && input.size > 3 * MAX_LENGTH) return undefined;
		const text = typeof input === 'string' ? input : await input.text();
		const data = parseClipboardData(text, MAX_LENGTH);
		if (!isFields(data) || data.version !== VERSION) return undefined;
		const images = new Map<string, Uint8Array>();
		for (const each of listOf(data.images)) {
			const [mark, base64] = listOf(each);
			if (!isText(mark) || !/^\d+-\d+$/.test(mark) || !isText(base64)) continue;
			const bytes = decodeBase64(base64);
			const picture = bytes && plain(bytes);
			if (picture) images.set(mark, picture);
		}
		const { stories, drawings, comments, styles, numbering, ranges } = selfContained({
			...data,
			images: undefined,
			carried: undefined,
		}) as Fields;
		const lists = isFields(stories) ? stories : {};
		const notes = checkedNotes({
			footnotes: listOf(lists.footnotes),
			endnotes: listOf(lists.endnotes),
		});
		const empty = createDocument();
		const { styleCatalogs } = soundSettings(
			{ styleCatalogs: { ...(isFields(styles) ? styles : {}), numberingToInstall: numbering } },
			empty,
		) as { styleCatalogs: Fields | null };
		const { paragraphStyles, characterStyles, numberingToInstall } = (styleCatalogs ??
			{}) as StyleCatalogs & { numberingToInstall?: NumberingCatalog };
		const model: DocumentModel = {
			...empty,
			...notes,
			...(paragraphStyles && { paragraphStyles }),
			...(characterStyles && { characterStyles }),
			...(numberingToInstall && { numberingCatalog: numberingToInstall }),
		};
		/** A picture of the copy is named by what it is, in place of a part. */
		const pictures = new Map([...images.keys()].map((mark) => [mark, mark]));
		const read = new Map<string, CopiedDrawing>();
		for (const each of listOf(drawings)) {
			const [token, image] = listOf(each);
			if (!isText(token)) continue;
			const holder = { type: 'paragraph', id: 'd', runs: [{ text: '', image }] };
			const [block] =
				checkedNotes({ footnotes: [{ id: '1', blocks: [holder] }] }).footnotes?.[0]?.blocks ?? [];
			const found = block?.type === 'paragraph' ? block.runs[0]?.image : undefined;
			const made = found && drawingCopy(found, 'd-', { picture: (picture) => picture });
			if (made) read.set(token, { image: made, pictures });
		}
		await readCarried(data.carried, pictures, read);
		await assertUsable(model, read, images);
		return {
			source: {},
			foreign: true,
			model,
			doc: schema.topNodeType.createAndFill()!,
			from: 0,
			to: 0,
			comments: readComments(comments),
			ranges: readRanges(ranges),
			images,
			pictures,
			drawings: read,
		};
	} catch {
		// Not a copy of this editor: what the HTML says is pasted.
		return undefined;
	}
}
