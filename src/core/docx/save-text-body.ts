import { deepEqual } from './deep-equal';
import type { Block, DocumentModel } from './model';
import { flatBlocks } from './parse-content-control';
import type { PackageContext } from './parse';
import { elements, first, named, type XmlDocument } from './xml';

interface TextBody {
	/** Uses the immutable source blocks and private copies of the edited plain paragraphs. */
	blocks: Block[];
	changes: ReadonlySet<number>;
}

interface SavedTextBody extends TextBody {
	document: WeakRef<XmlDocument>;
	serialize: (document: XmlDocument) => string;
}

const savedBodies = new WeakMap<PackageContext, SavedTextBody>();

/** Isolates text-only edits of existing plain paragraphs from package or formatting changes. */
export function textBodyForSave(
	model: DocumentModel,
	source: PackageContext,
): TextBody | undefined {
	const base = source.base;
	if (
		source.strict ||
		source.sourceXml.includes('fldChar') ||
		source.sourceXml.includes('fldSimple')
	)
		return undefined;
	if (
		base.blocks.length !== model.blocks.length ||
		!deepEqual({ ...model, blocks: base.blocks }, base)
	)
		return undefined;
	const blocks = base.blocks.slice();
	const changes = new Set<number>();
	for (const [index, block] of model.blocks.entries()) {
		const original = base.blocks[index];
		if (deepEqual(block, original)) continue;
		if (block.type !== 'paragraph' || original?.type !== 'paragraph' || block.id !== original.id)
			return undefined;
		const before = original.runs[0];
		const after = block.runs[0];
		if (
			Object.keys(original).length !== 3 ||
			Object.keys(block).length !== 3 ||
			original.runs.length !== 1 ||
			block.runs.length !== 1 ||
			!before ||
			!after ||
			Object.keys(before).length !== 1 ||
			Object.keys(after).length !== 1 ||
			typeof before.text !== 'string' ||
			typeof after.text !== 'string'
		)
			return undefined;
		blocks[index] = { type: 'paragraph', id: block.id, runs: [{ text: after.text }] };
		changes.add(index);
	}
	return changes.size ? { blocks, changes } : undefined;
}

export function takeSavedTextBody(source: PackageContext, body: TextBody) {
	const saved = savedBodies.get(source);
	const document = saved?.document.deref();
	if (!saved || !document) return undefined;
	// A save reverting an old edit starts from the original XML, including its run markup.
	for (const index of saved.changes) if (!body.changes.has(index)) return undefined;
	if (!hasPlainTextChanges(document, body, saved.changes)) return undefined;
	savedBodies.delete(source);
	return { document, serialize: saved.serialize, blocks: saved.blocks };
}

/** The model can read past opaque markup, so confirm newly edited paragraphs in the source. */
export function hasPlainTextChanges(
	document: XmlDocument,
	body: TextBody,
	previousChanges?: ReadonlySet<number>,
): boolean {
	let source: ReturnType<typeof flatBlocks> | undefined;
	for (const index of body.changes) {
		if (previousChanges?.has(index)) continue;
		if (!source) {
			const root = first(document.documentElement, 'body');
			if (!root) return false;
			source = flatBlocks(root);
		}
		const paragraph = source[index];
		if (!paragraph || paragraph.control || paragraph.outer) return false;
		const [run, ...other] = elements(paragraph.element);
		if (!run || !named(run, 'r') || other.length) return false;
		const [text, ...properties] = elements(run);
		if (!text || !named(text, 't') || properties.length || elements(text).length) return false;
	}
	return true;
}

export function rememberSavedTextBody(
	source: PackageContext,
	body: TextBody,
	document: XmlDocument,
	serialize: SavedTextBody['serialize'],
): void {
	savedBodies.set(source, { ...body, document: new WeakRef(document), serialize });
}
