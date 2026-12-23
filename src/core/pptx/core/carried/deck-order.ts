/**
 * The order of the slides in a package, and whether the jumps of an element fit it.
 *
 * The model names the slide a link or a zoom leads to by its position. A copy keeps such a jump only
 * in the same file opened again, and only while every position still names the same slide.
 *
 * @module core/carried/deck-order
 */
import { parseRelationships, resolvePartPath } from '../../../opc/relationships';
import { NS } from '../../../xml/index';
import type { PptxElement } from '../types';
import { isMarkupField } from './format';
import { readXmlPart } from './gather';

const PRESENTATION = 'ppt/presentation.xml';
const PRESENTATION_RELS = 'ppt/_rels/presentation.xml.rels';

type ReadPart = (part: string) => Promise<Uint8Array | undefined>;

export interface DeckOrder {
	/** Slide parts and numeric slide ids by position. */
	readonly slides: readonly { readonly part: string; readonly id: string }[];
	/** Position of the first slide of each section. */
	readonly sections: ReadonlyMap<string, number>;
}

async function readOrder(read: ReadPart): Promise<{ key: string; order: DeckOrder } | undefined> {
	const [xml, rels] = await Promise.all([read(PRESENTATION), read(PRESENTATION_RELS)]);
	const parsed = xml && readXmlPart(xml);
	if (!parsed || !rels) return undefined;
	const { document } = parsed;
	const relationships = parseRelationships(new TextDecoder().decode(rels));
	const slides = Array.from(document.getElementsByTagNameNS(NS.p, 'sldId')).map((node) => ({
		id: node.getAttribute('id') ?? '',
		part: resolvePartPath(
			PRESENTATION,
			relationships.get(node.getAttributeNS(NS.r, 'id') ?? '')?.target ?? '',
		),
	}));
	const sections = new Map<string, number>();
	for (const section of Array.from(document.getElementsByTagNameNS('*', 'section'))) {
		const first = section.getElementsByTagNameNS('*', 'sldId')[0]?.getAttribute('id');
		const at = slides.findIndex(({ id }) => id === first);
		if (at >= 0) sections.set(section.getAttribute('id') ?? '', at);
	}
	const shows = Array.from(document.getElementsByTagNameNS(NS.p, 'custShow')).map((show) =>
		Array.from(show.getElementsByTagNameNS(NS.p, 'sld'), (slide) =>
			slide.getAttributeNS(NS.r, 'id'),
		),
	);
	return { key: JSON.stringify([slides, [...sections], shows]), order: { slides, sections } };
}

/** The order of the slides when both packages have the same one. */
export async function sharedOrder(a: ReadPart, b: ReadPart): Promise<DeckOrder | undefined> {
	const [left, right] = await Promise.all([readOrder(a), readOrder(b)]);
	return left && left.key === right?.key ? left.order : undefined;
}

type Fields = Record<string, unknown>;

/** Whether every slide `element` jumps to by position is the one it names in the file. */
export function jumpsFit(element: PptxElement, source: string, order: DeckOrder): boolean {
	const seen = new WeakSet<object>();
	const slideOf = (target: unknown): string | undefined =>
		typeof target === 'string' ? resolvePartPath(source, target) : undefined;
	const fits = (value: unknown): boolean => {
		if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value) || seen.has(value))
			return true;
		seen.add(value);
		const node = value as Fields;
		const link = typeof node.hyperlinkTargetSlideIndex === 'number';
		const at = link ? node.hyperlinkTargetSlideIndex : node.targetSlideIndex;
		if (typeof at === 'number' && value !== element && !('sectionId' in node)) {
			const target = slideOf(link ? node.hyperlink : node.url);
			if (target === undefined || order.slides[at]?.part !== target) return false;
		}
		return Object.entries(node).every(
			([key, child]) => isMarkupField(key) || key === 'children' || fits(child),
		);
	};
	if (!fits(element)) return false;
	if (element.type !== 'zoom') return true;
	const sections = element.summaryTargets?.length
		? element.summaryTargets
		: element.targetSectionId !== undefined
			? [{ sectionId: element.targetSectionId, targetSlideIndex: element.targetSlideIndex }]
			: undefined;
	if (sections)
		return sections.every((zoom) => order.sections.get(zoom.sectionId) === zoom.targetSlideIndex);
	const id = order.slides[element.targetSlideIndex]?.id;
	return id !== undefined && zoomedSlide(element.rawXml) === id;
}

/** The slide id in the markup of a slide zoom. */
function zoomedSlide(value: unknown): string | undefined {
	if (typeof value !== 'object' || value === null) return undefined;
	const node = value as Fields;
	if (node['@_sldId'] !== undefined) return String(node['@_sldId']);
	for (const child of Object.values(node)) {
		const id = zoomedSlide(child);
		if (id !== undefined) return id;
	}
	return undefined;
}
