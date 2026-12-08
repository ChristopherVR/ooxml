import { RELATIONSHIP_TYPES, parseRelationships, relationshipsPartFor } from '../../opc/index';
import { openZip } from '../../opc/zip-limits';
import { isWordNavigableHref } from '../hyperlink';
import type { DocumentModel, HeaderFooterContent, Paragraph, Revision, TextRun } from '../model';
import { elements, getR, named, parseReadOnly, REL_NS, WORD_NS } from '../xml';

function isLiteralWebLink(href: unknown): href is string {
	return isWordNavigableHref(href) && /^https?:\/\/.+/i.test(href) && !/["\\\s]/u.test(href);
}

/** Word compares a changed hyperlink as a complete field, including its URL and displayed text. */
export function trackedLinkField(run: TextRun, revision: Revision): TextRun[] {
	const href = run.link?.href;
	if (!isLiteralWebLink(href)) throw new Error('Expected a verified literal header/footer link.');
	const { link: _link, ...display } = run;
	return [
		{ text: '', fieldChar: 'begin', revision },
		{ text: '', fieldCode: `HYPERLINK "${href}"`, revision },
		{ text: '', fieldChar: 'separate', revision },
		{ ...display, revision },
		{ text: '', fieldChar: 'end', revision },
	];
}

function singleLinkParagraph(story: HeaderFooterContent): Paragraph | undefined {
	const [block] = story.blocks;
	const run = block?.type === 'paragraph' && block.runs.length === 1 ? block.runs[0] : undefined;
	return story.blocks.length === 1 &&
		block?.type === 'paragraph' &&
		(!block.style || block.style === 'Header' || block.style === 'Footer') &&
		run?.text &&
		(!run.style || run.style === 'Hyperlink') &&
		!run.field &&
		isLiteralWebLink(run.link?.href) &&
		!run.link?.anchor &&
		!run.link?.tooltip
		? block
		: undefined;
}

/** Certify that rebuilding this story only requires a plain paragraph and one safe external link. */
export async function simpleHeaderFooterLinks(
	input: Uint8Array,
	model: DocumentModel,
): Promise<ReadonlySet<string>> {
	const candidates = new Map<string, Paragraph>();
	for (const section of model.sections ?? []) {
		for (const slots of [section.headers, section.footers]) {
			for (const story of [slots?.default, slots?.first, slots?.even]) {
				if (!story?.partName) continue;
				const paragraph = singleLinkParagraph(story);
				if (paragraph) candidates.set(story.partName, paragraph);
			}
		}
	}
	const verified = new Set<string>();
	if (!candidates.size) return verified;
	const zip = await openZip(input);
	for (const [part, paragraph] of candidates) {
		const xml = await zip.file(part)?.async('string');
		if (!xml) continue;
		const root = parseReadOnly(xml).documentElement;
		if (!named(root, 'hdr') && !named(root, 'ftr')) continue;
		const body = elements(root);
		if (body.length !== 1 || !named(body[0], 'p')) continue;
		const items = elements(body[0]!);
		if (named(items[0], 'pPr')) {
			const properties = elements(items.shift()!);
			if (properties.length > 1 || properties.some((node) => !named(node, 'pStyle'))) continue;
		}
		const [link] = items;
		if (
			items.length !== 1 ||
			!link ||
			!named(link, 'hyperlink') ||
			Array.from(link.attributes).some(
				(attr) =>
					!(attr.namespaceURI === REL_NS && attr.localName === 'id') &&
					!(attr.namespaceURI === WORD_NS && attr.localName === 'history'),
			)
		)
			continue;
		const runs = elements(link);
		if (runs.length !== 1 || !named(runs[0], 'r')) continue;
		const content = elements(runs[0]!);
		if (named(content[0], 'rPr')) {
			const properties = elements(content.shift()!);
			if (properties.length > 1 || properties.some((node) => !named(node, 'rStyle'))) continue;
		}
		if (content.length !== 1 || !named(content[0], 't')) continue;
		const id = getR(link, 'id');
		const relations = parseRelationships(
			await zip.file(relationshipsPartFor(part))?.async('string'),
		);
		const relation = id && relations.get(id);
		if (
			relations.size === 1 &&
			relation &&
			relation.type === RELATIONSHIP_TYPES.hyperlink &&
			relation.mode === 'External' &&
			relation.target === paragraph.runs[0]!.link?.href
		)
			verified.add(part);
	}
	return verified;
}
