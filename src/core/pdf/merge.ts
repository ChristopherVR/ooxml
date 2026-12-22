/**
 * Joins PDF files: the pages of each file follow those of the one before, drawn exactly as they
 * were, with an outline that names where each file starts. What acts rather than draws is left
 * behind: scripts, actions, attached files, form fields (their saved appearance stays), the
 * structure tree and links within a file. Web and mail links stay.
 */
import { PdfDocument, type PdfLimits, type PdfPageNode } from './document';
import { PdfCopier, PdfObjectWriter, type PdfCopyLimits } from './merge-copy';
import {
	decodeTextString,
	isDict,
	isName,
	isNumber,
	PdfRef,
	PdfStream,
	PdfString,
	type PdfDict,
	type PdfValue,
} from './objects';

/** A file opened for joining. */
export interface PdfMergeSource {
	readonly document: PdfDocument;
	readonly title: string;
	/** What copying it may cost; the defaults, without a deadline, suit a file from someone else. */
	readonly limits?: Partial<PdfCopyLimits>;
}

export interface PdfMergeResult {
	bytes: Uint8Array<ArrayBuffer>;
	/** Notes, stamps and form fields whose look the file does not give, and links that are too long. */
	undrawn: number;
}

const COPY_LIMITS = { maxObjects: 300_000, maxBytes: 256 * 1024 * 1024, maxAnnotations: 5_000 };
/** The longest link address kept, in bytes. */
const MAX_URI = 2048;
/** Annotation flags: hidden, and read-only, set on what was a form field. */
const HIDDEN = 2;
const READ_ONLY = 64;

/** Open a file for joining. Throws for a damaged or encrypted one, or one without pages. */
export async function openForMerge(
	bytes: Uint8Array,
	limits: PdfLimits = {},
): Promise<PdfDocument> {
	const document = await PdfDocument.open(bytes, { limits });
	if (document.decryptor) throw new Error('The PDF is protected.');
	if (!document.pages.length) throw new Error('The PDF has no pages.');
	return document;
}

/**
 * The normal appearance of an annotation: a stream, or the one its state selects; `null` when its
 * state draws nothing, `undefined` when the file does not say how it looks.
 */
async function appearance(
	document: PdfDocument,
	annotation: PdfDict,
): Promise<PdfRef | null | undefined> {
	let normal = (await document.dict(annotation.get('AP')))?.get('N');
	const resolved = await document.resolve(normal);
	if (isDict(resolved)) {
		const state = await document.resolve(annotation.get('AS'));
		// A check box that is not ticked, or a radio button not chosen, draws nothing.
		if (isName(state, 'Off') && !resolved.has('Off')) return null;
		normal = isName(state) ? resolved.get(state.name) : undefined;
	}
	return normal instanceof PdfRef && (await document.resolve(normal)) instanceof PdfStream
		? normal
		: undefined;
}

/** An annotation that draws or links, `null` for one whose look is not known, or nothing. */
async function annotationText(
	copier: PdfCopier,
	value: PdfValue,
): Promise<string | null | undefined> {
	const document = copier.source;
	const annotation = await document.dict(value);
	const rect = await document.resolve(annotation?.get('Rect'));
	if (!annotation || !Array.isArray(rect) || rect.length !== 4 || !rect.every(isNumber))
		return undefined;
	const flags = await document.resolve(annotation.get('F'));
	const box = `/Type /Annot /Rect ${copier.text(rect)}`;
	if (isName(await document.resolve(annotation.get('Subtype')), 'Link')) {
		const action = await document.dict(annotation.get('A'));
		if (!isName(await document.resolve(action?.get('S')), 'URI')) return undefined;
		const uri = await document.resolve(action?.get('URI'));
		if (!(uri instanceof PdfString)) return undefined;
		// Measured first: many links can share one address of megabytes.
		if (uri.bytes.length > MAX_URI) return null;
		if (!/^(?:https?|mailto):/i.test(decodeTextString(uri) ?? '')) return undefined;
		return `<< ${box} /Subtype /Link /F 4 /Border [0 0 0] /A << /S /URI /URI ${copier.text(uri)} >> >>`;
	}
	if (isName(await document.resolve(annotation.get('Subtype')), 'Popup')) return undefined;
	const drawn = await appearance(document, annotation);
	if (isNumber(flags) && flags & HIDDEN) return undefined;
	if (!drawn) return drawn === null ? undefined : null;
	const shown = (isNumber(flags) ? flags & 0xff : 4) | READ_ONLY;
	// The layer it belongs to, which may be hidden.
	const layer = annotation.get('OC');
	const layerText = layer ? ` /OC ${copier.text(layer)}` : '';
	return `<< ${box} /Subtype /Stamp /F ${shown}${layerText} /AP << /N ${copier.text(drawn)} >> >>`;
}

async function pageText(
	copier: PdfCopier,
	node: PdfPageNode,
	parent: number,
	undrawn: () => void,
): Promise<string> {
	const document = copier.source;
	const { dict } = node;
	const annotations: string[] = [];
	const listed = await document.resolve(dict.get('Annots'));
	if (Array.isArray(listed)) {
		if (listed.length > copier.limits.maxAnnotations)
			throw new Error('A PDF page has too many annotations.');
		for (const item of listed) {
			copier.checkTime();
			const text = await annotationText(copier, item);
			if (text) annotations.push(text);
			else if (text === null) undrawn();
		}
	}
	// A page whose content is missing would be blank without a word.
	const contents = dict.get('Contents');
	if (contents instanceof PdfRef && (await document.resolve(contents)) === undefined)
		throw new Error('The PDF is damaged.');
	const group = await document.resolve(dict.get('Group'));
	const unit = await document.resolve(dict.get('UserUnit'));
	return [
		`<< /Type /Page /Parent ${parent} 0 R`,
		`/MediaBox ${copier.text(node.mediaBox)} /CropBox ${copier.text(node.cropBox)}`,
		...(node.rotate ? [`/Rotate ${node.rotate}`] : []),
		`/Resources ${copier.shared(node.resources)} 0 R`,
		...(dict.has('Contents') ? [`/Contents ${copier.text(dict.get('Contents'))}`] : []),
		...(isDict(group) ? [`/Group ${copier.text(group)}`] : []),
		...(isNumber(unit) ? [`/UserUnit ${copier.text(unit)}`] : []),
		...(annotations.length ? [`/Annots [${annotations.join(' ')}]`] : []),
		'>>',
	].join(' ');
}

/**
 * The layers of a file, those it starts with hidden (without the list, a viewer shows them) and
 * those it shows only on screen or only in print (`/AS`).
 */
async function layers(
	copier: PdfCopier,
): Promise<{ all: string[]; off: string[]; auto: string[] }> {
	const document = copier.source;
	const properties = await document.dict((await document.catalog())?.get('OCProperties'));
	const settings = await document.dict(properties?.get('D'));
	const refs = async (value: PdfValue | undefined) => {
		const list = await document.resolve(value);
		return Array.isArray(list) ? list.filter((item) => item instanceof PdfRef) : [];
	};
	const all = await refs(properties?.get('OCGs'));
	const on = new Set((await refs(settings?.get('ON'))).map((ref) => ref.key));
	const off = new Set((await refs(settings?.get('OFF'))).map((ref) => ref.key));
	const hidden = isName(await document.resolve(settings?.get('BaseState')), 'OFF')
		? all.filter((ref) => !on.has(ref.key))
		: all.filter((ref) => off.has(ref.key));
	const auto = await document.resolve(settings?.get('AS'));
	return {
		all: all.map((ref) => copier.text(ref)),
		off: hidden.map((ref) => copier.text(ref)),
		auto: Array.isArray(auto) ? auto.map((use) => copier.text(use)) : [],
	};
}

/** Text as a PDF string: UTF-16 with its byte order mark, in hexadecimal. */
const textString = (text: string): string =>
	`<feff${Array.from({ length: text.length }, (_, at) => text.charCodeAt(at).toString(16).padStart(4, '0')).join('')}>`;

/**
 * One file of the pages of `sources`, in order. The first gives the document its information,
 * metadata, language and output intent, so a PDF/A file stays one when the pages after it allow it.
 */
export async function mergePdfs(sources: readonly PdfMergeSource[]): Promise<PdfMergeResult> {
	const target = new PdfObjectWriter();
	const [catalog, tree, outline] = [target.allocate(), target.allocate(), target.allocate()];
	const kids: number[] = [];
	let undrawn = 0;
	const items: { id: number; title: string; page: number }[] = [];
	const groups = { all: [] as string[], off: [] as string[], auto: [] as string[] };
	let entries = '';
	let trailer = `/Root ${catalog} 0 R`;
	for (const [index, { document, title, limits }] of sources.entries()) {
		const copier = new PdfCopier(document, target, {
			...COPY_LIMITS,
			deadline: Infinity,
			...limits,
		});
		items.push({ id: target.allocate(), title, page: kids.length });
		const layer = await layers(copier);
		for (const kind of ['all', 'off', 'auto'] as const)
			for (const item of layer[kind]) groups[kind].push(item);
		for (const node of document.pages) {
			const id = target.allocate();
			kids.push(id);
			copier.write(id, await pageText(copier, node, tree, () => undrawn++));
		}
		if (!index) {
			const own = await document.catalog();
			for (const key of ['Metadata', 'OutputIntents', 'Lang', 'ViewerPreferences'])
				if (own?.has(key)) entries += ` /${key} ${copier.text(own.get(key))}`;
			for (const key of ['Info', 'ID'])
				if (document.xref.trailer.has(key))
					trailer += ` /${key} ${copier.text(document.xref.trailer.get(key))}`;
		}
		await copier.flush();
	}
	if (groups.all.length)
		entries += ` /OCProperties << /OCGs [${groups.all.join(' ')}] /D << /Name (Default) /OFF [${groups.off.join(' ')}]${groups.auto.length ? ` /AS [${groups.auto.join(' ')}]` : ''} >> >>`;
	items.forEach((item, index) => {
		const link = (key: string, other: { id: number } | undefined) =>
			other ? ` /${key} ${other.id} 0 R` : '';
		target.object(
			item.id,
			`<< /Title ${textString(item.title)} /Parent ${outline} 0 R /Dest [${kids[item.page]} 0 R /Fit]${link('Prev', items[index - 1])}${link('Next', items[index + 1])} >>`,
		);
	});
	target.object(
		outline,
		`<< /Type /Outlines /First ${items[0]!.id} 0 R /Last ${items.at(-1)!.id} 0 R /Count ${items.length} >>`,
	);
	target.object(
		tree,
		`<< /Type /Pages /Count ${kids.length} /Kids [${kids.map((id) => `${id} 0 R`).join(' ')}] >>`,
	);
	target.object(
		catalog,
		`<< /Type /Catalog /Pages ${tree} 0 R /Outlines ${outline} 0 R /PageMode /UseOutlines${entries} >>`,
	);
	return { bytes: target.finish(trailer), undrawn };
}
