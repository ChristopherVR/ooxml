import { RELATIONSHIP_TYPES, parseRelationships, relationshipsPartFor } from '../../opc/index';
import { openZip } from '../../opc/zip-limits';
import { isWordNavigableHref } from '../hyperlink';
import type { DocumentModel, HeaderFooterContent, Paragraph, Revision, TextRun } from '../model';
import { elements, getR, named, parseReadOnly, REL_NS, WORD_NS, type XmlElement } from '../xml';
import type { CompareContext } from './context';
import { compareStory } from './story';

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

interface SimpleHeaderFooterLink {
	paragraph: Paragraph;
	run: TextRun;
	index: number;
	prefix: TextRun | undefined;
	suffix: TextRun | undefined;
}

/**
 * Word compares a retargeted link with its unchanged label as a whole field, separate from an
 * independently edited plain run on one side, while the other side stays unchanged.
 */
export function canCompareLinkNeighbours(
	before: SimpleHeaderFooterLink,
	after: SimpleHeaderFooterLink,
): boolean {
	const samePrefix = before.prefix?.text === after.prefix?.text;
	const sameSuffix = before.suffix?.text === after.suffix?.text;
	if (samePrefix && sameSuffix) return true;
	if (!samePrefix && !sameSuffix) return false;
	return (
		Boolean(
			before.prefix?.text && after.prefix?.text && before.suffix?.text && after.suffix?.text,
		) &&
		before.run.text === after.run.text &&
		before.run.link?.href !== after.run.link?.href
	);
}

export function comparePlainLinkNeighbour(
	before: TextRun | undefined,
	after: TextRun | undefined,
	context: CompareContext,
): TextRun[] {
	if (!after) return [];
	if (!before || before.text === after.text) return [after];
	// Diff the plain words alone so that no unchanged punctuation or text joins the link's field.
	const id = context.blockId();
	const [paragraph] = compareStory(
		[{ type: 'paragraph', id, runs: [before] }],
		[{ type: 'paragraph', id, runs: [after] }],
		context,
	);
	if (paragraph?.type !== 'paragraph') throw new Error('Expected a compared plain link neighbour.');
	return paragraph.runs;
}

function singleLinkParagraph(story: HeaderFooterContent): SimpleHeaderFooterLink | undefined {
	const [paragraph] = story.blocks;
	if (
		story.blocks.length !== 1 ||
		paragraph?.type !== 'paragraph' ||
		(paragraph.style && paragraph.style !== 'Header' && paragraph.style !== 'Footer')
	)
		return undefined;
	const index = paragraph.runs.findIndex((run) => run.link);
	const run = paragraph.runs[index];
	if (
		!run?.text ||
		index > 1 ||
		paragraph.runs.length - index > 2 ||
		(run.style && run.style !== 'Hyperlink') ||
		run.field ||
		!isLiteralWebLink(run.link?.href) ||
		run.link?.anchor ||
		run.link?.tooltip
	)
		return undefined;
	return {
		paragraph,
		run,
		index,
		prefix: paragraph.runs[index - 1],
		suffix: paragraph.runs[index + 1],
	};
}

function isPlainTextRun(node: XmlElement): boolean {
	if (!named(node, 'r')) return false;
	const contents = elements(node);
	return contents.length === 1 && named(contents[0], 't');
}

export type SimpleHeaderFooterLinks = ReadonlyMap<string, SimpleHeaderFooterLink>;

/** Certify that rebuilding this story only requires plain text and one safe external link. */
export async function simpleHeaderFooterLinks(
	input: Uint8Array,
	model: DocumentModel,
): Promise<SimpleHeaderFooterLinks> {
	const candidates = new Map<string, SimpleHeaderFooterLink>();
	for (const section of model.sections ?? []) {
		for (const slots of [section.headers, section.footers]) {
			for (const story of [slots?.default, slots?.first, slots?.even]) {
				if (!story?.partName) continue;
				const link = singleLinkParagraph(story);
				if (link) candidates.set(story.partName, link);
			}
		}
	}
	const verified = new Map<string, SimpleHeaderFooterLink>();
	if (!candidates.size) return verified;
	const zip = await openZip(input);
	for (const [part, candidate] of candidates) {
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
		const link = items[candidate.index];
		if (
			items.length !== candidate.paragraph.runs.length ||
			items.some((item, index) => index !== candidate.index && !isPlainTextRun(item)) ||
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
			relation.target === candidate.run.link?.href
		)
			verified.set(part, candidate);
	}
	return verified;
}
