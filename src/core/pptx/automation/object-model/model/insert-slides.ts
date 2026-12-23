/** `insertSlidesFromBase64`: slides of another presentation, copied by the package importer. */
import { decodeBase64 } from '../../../../digest/base64';
import { openZip } from '../../../../opc/zip-limits';
import { importSlidePackage } from '../../../core/builders/sdk/import-slide-package';
import { deleteSlideMaster } from '../../../core/builders/sdk/master-layout-crud-master';
import { PptxHandler } from '../../../core/PptxHandler';
import type { PptxData, PptxSlideLayout } from '../../../index';
import { arrayBufferOf } from '../../execution';
import { readSlideParts } from '../../package/part-owner';
import { PowerPointApiError, invalid, unsupported } from '../errors';
import type { DeckTransaction } from '../runtime/deck-transaction';

export interface InsertSlideOptions {
	/** An `InsertSlideFormatting`: `KeepSourceFormatting` (the default) or `UseDestinationTheme`. */
	formatting?: string;
	/** The slides to insert, by their id in the source. Every slide when left out. */
	sourceSlideIds?: string[];
	/** The slide to insert after. The start of the presentation when left out. */
	targetSlideId?: string;
}

/** The slide number of `267#762514283`, the form ids of saved slides have, or of a plain `267`. */
export function slideNumberOf(id: unknown): string {
	const number = typeof id === 'string' ? /^(\d{1,10})(?:#\d*)?$/u.exec(id)?.[1] : undefined;
	if (number === undefined) throw slideNotFound(id);
	return number;
}

const slideNotFound = (id: unknown) =>
	new PowerPointApiError('SlideNotFound', `There is no slide "${String(id).slice(0, 100)}"`);

function parseOptions(value: unknown): InsertSlideOptions & { formatting: string } {
	const options = (value ?? {}) as InsertSlideOptions;
	for (const name of Object.keys(options))
		if (!['formatting', 'sourceSlideIds', 'targetSlideId'].includes(name))
			throw unsupported(`The option "${name}" is not supported`);
	const formatting = options.formatting ?? 'KeepSourceFormatting';
	if (formatting !== 'KeepSourceFormatting' && formatting !== 'UseDestinationTheme')
		throw invalid('"formatting" is KeepSourceFormatting or UseDestinationTheme');
	if (options.sourceSlideIds !== undefined && !Array.isArray(options.sourceSlideIds))
		throw invalid('"sourceSlideIds" is an array of slide ids');
	return { ...options, formatting };
}

export async function insertSlides(
	transaction: DeckTransaction,
	base64: unknown,
	value: unknown,
): Promise<void> {
	const options = parseOptions(value);
	const source = typeof base64 === 'string' ? decodeBase64(base64) : undefined;
	if (!source?.length) throw invalid('Expected a presentation as Base64');
	const bytes = await transaction.flush();

	const sourceIds = (await readSlideParts(await openZip(source))).map(({ id }) => id);
	const wanted = options.sourceSlideIds?.map(slideNumberOf);
	const missing = wanted?.find((id) => !sourceIds.includes(id));
	if (missing !== undefined) throw slideNotFound(missing);
	// The source order is kept, whatever order the ids are given in.
	const slideIndices = sourceIds.flatMap((id, index) =>
		!wanted || wanted.includes(id) ? [index] : [],
	);

	const ids = (await readSlideParts(await openZip(bytes))).map(({ id }) => id);
	const target =
		options.targetSlideId === undefined ? -1 : ids.indexOf(slideNumberOf(options.targetSlideId));
	if (options.targetSlideId !== undefined && target < 0) throw slideNotFound(options.targetSlideId);
	if (slideIndices.length === 0) return;

	const mastersBefore = mastersOf(await transaction.deck());
	transaction.countSave();
	const imported = await importSlidePackage(bytes, source, { slideIndices, insertAt: target + 1 });
	transaction.insertedSlides(imported.bytes, target + 1, slideIndices.length);
	transaction.markChanged();
	if (options.formatting === 'UseDestinationTheme')
		await useDestinationTheme(transaction, target, slideIndices.length, mastersBefore);
}

const mastersOf = (data: PptxData) => new Set(data.slideMasters?.map(({ path }) => path));

/** Moves the inserted slides to layouts the presentation had, and drops the masters they brought. */
async function useDestinationTheme(
	transaction: DeckTransaction,
	target: number,
	count: number,
	mastersBefore: ReadonlySet<string>,
): Promise<void> {
	const data = await transaction.edit();
	const layouts = (data.slideMasters ?? []).flatMap((master) =>
		(master.layouts ?? []).map((layout) => ({ master: master.path, layout })),
	);
	const own = layouts.filter(({ master }) => mastersBefore.has(master));
	const neighbour = data.slides[target]?.layoutPath;
	const home =
		own.find(({ layout }) => layout.path === neighbour)?.master ?? own[0]?.master ?? undefined;
	const candidates = own.filter(({ master }) => master === home).map(({ layout }) => layout);
	if (!candidates[0]) throw new Error('The presentation has no layout to use');
	for (const slide of data.slides.slice(target + 1, target + 1 + count)) {
		const from = layouts.find(({ layout }) => layout.path === slide.layoutPath)?.layout;
		const layout: PptxSlideLayout =
			candidates.find((candidate) => from?.name !== undefined && candidate.name === from.name) ??
			candidates[0];
		slide.layoutPath = layout.path;
		if (layout.name !== undefined) slide.layoutName = layout.name;
	}
	transaction.replaceBytes(await withoutMasters(await transaction.flush(), mastersBefore));
}

async function withoutMasters(bytes: Uint8Array, keep: ReadonlySet<string>): Promise<Uint8Array> {
	let handler = new PptxHandler();
	try {
		let data = await handler.load(arrayBufferOf(bytes));
		let removed = false;
		for (const path of [...mastersOf(data)].filter((candidate) => !keep.has(candidate))) {
			const result = await deleteSlideMaster(handler, data, path);
			if (!result.ok) throw new Error('An inserted slide still uses its own slide master');
			if (result.handler !== handler) handler.dispose();
			({ handler, data } = result);
			removed = true;
		}
		return removed ? await handler.save(data.slides) : bytes;
	} finally {
		handler.dispose();
	}
}
