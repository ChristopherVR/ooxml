/** `insertSlidesFromBase64`: slides of another presentation, copied by the package importer. */
import { decodeBase64 } from '../../../../digest/base64';
import { openZip } from '../../../../opc/zip-limits';
import { importSlidePackage } from '../../../core/builders/sdk/import-slide-package';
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

	transaction.countSave();
	const imported = await importSlidePackage(bytes, source, {
		slideIndices,
		insertAt: target + 1,
		useDestinationTheme: options.formatting === 'UseDestinationTheme',
	});
	transaction.insertedSlides(imported.bytes, target + 1, slideIndices.length);
	transaction.markChanged();
}
