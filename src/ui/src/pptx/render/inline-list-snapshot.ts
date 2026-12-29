import type { PptxElement, PptxTextProperties, TextSegment } from 'ooxml-core/pptx';
import {
	ELEMENT_PARAGRAPH_GEOMETRY_KEYS,
	breakAutoNumberRun,
	createAutoNumberSequence,
	nextAutoNumber,
} from 'ooxml-core/pptx';

import { resolveParagraphBullet } from './bullet-list';
import { isBulletMarkerSegment } from './bullet-toggle';
import { adoptInlineListBlocks } from './inline-list-adopt';
import { settleInlineListDeletions } from './inline-list-deletion';
import { readInlineListProvenance, recordInlineListProvenance } from './inline-list-provenance';
import { readInlineListRuns } from './inline-list-run-reader';
import { inlineListParagraphMetadata, inlineListSession } from './inline-list-seed';
import type {
	InlineListReadResult,
	InlineListSeed,
	InlineTextEditSnapshot,
} from './inline-list-types';
import { readEditableText } from './inline-text-extract';
import { buildParagraphs } from './text-paragraphs';

export function readInlineListSnapshot(
	seed: InlineListSeed,
	root: HTMLElement,
): InlineListReadResult {
	const fallback = (reason: string): InlineListReadResult => ({
		kind: 'unsupported',
		reason,
		text: readEditableText(root),
	});
	const session = inlineListSession(seed);
	if (!session) {
		return fallback('unknown-session');
	}
	settleInlineListDeletions(session, root);
	adoptInlineListBlocks(session, root);
	const blocks = Array.from(root.childNodes).filter(
		(node) => node.nodeType === 1 || (node.nodeType === 3 && Boolean(node.nodeValue)),
	);
	if (
		blocks.some((node) => !(node instanceof HTMLElement) || !['DIV', 'P'].includes(node.tagName))
	) {
		return fallback('unsupported-paragraph-structure');
	}
	const segments: TextSegment[] = [];
	const origins: (Node | undefined)[] = [];
	const text: string[] = [];
	const sequence = createAutoNumberSequence();
	let unchanged = blocks.length === seed.paragraphs.length;
	for (const [position, node] of blocks.entries()) {
		const block = node as HTMLElement;
		const identity = session.standIns.get(block) ?? block;
		const original = session.paragraphNodes.get(identity);
		const token = block.dataset.pptxListParagraph ?? '';
		const format = session.formats.get(token);
		if (!format) {
			return fallback('unknown-paragraph-token');
		}
		const sourceIndex = original ?? session.paragraphTokens.get(token);
		const source = sourceIndex === undefined ? undefined : session.paragraphs[sourceIndex];
		const carrier = source?.segments[0] ?? source?.terminator;
		// Native full-body replacement may remove every run wrapper. The validated
		// paragraph descriptor still supplies body context, never marker metadata.
		const bodyStyle =
			sourceIndex === undefined ? undefined : seed.paragraphs[sourceIndex]?.runs[0]?.style;
		const body = readInlineListRuns(session, block, bodyStyle);
		if (!body) {
			return fallback('unsupported-run-structure');
		}
		const { runs } = body;
		const bodyText = runs.map((run) => (run.isLineBreak ? '\n' : run.text)).join('');
		text.push(bodyText);
		unchanged &&=
			original === position &&
			token === seed.paragraphs[position].token &&
			body.unchanged &&
			bodyText === seed.paragraphs[position].runs.map((run) => run.text).join('') &&
			runs.every(
				(run, index) =>
					JSON.stringify(run.style) ===
					JSON.stringify(seed.paragraphs[position].runs[index]?.style),
			);
		if (!runs.length) {
			runs.push({
				text: '',
				style: structuredClone(carrier?.paragraphInsertionStyle ?? carrier?.style ?? {}),
			});
			body.origins.push(identity);
		}
		if (carrier) {
			if (original !== undefined) {
				Object.assign(runs[0], inlineListParagraphMetadata(carrier));
			}
		}
		const first = runs[0];
		delete first.style.listType;
		first.bulletInfo = format.bulletInfo ? structuredClone(format.bulletInfo) : undefined;
		first.paragraphLevel = format.paragraphLevel;
		if (format.paragraphProperties) {
			const geometry = { ...first.paragraphProperties };
			for (const key of ELEMENT_PARAGRAPH_GEOMETRY_KEYS) {
				delete geometry[key];
			}
			first.paragraphProperties = { ...geometry, ...structuredClone(format.paragraphProperties) };
		}
		if (bodyText.length > 0) {
			delete first.paragraphInsertionStyle;
		} else if (first.paragraphInsertionStyle) {
			first.paragraphInsertionStyle = structuredClone(first.style);
		}
		const bullet = resolveParagraphBullet(first);
		if (bullet?.isNumbered && first.bulletInfo?.autoNumType) {
			const start = first.bulletInfo.autoNumStartAt ?? 1;
			first.bulletInfo.paragraphIndex =
				nextAutoNumber(sequence, first.paragraphLevel ?? 0, first.bulletInfo.autoNumType, start) -
				start;
		} else {
			breakAutoNumberRun(sequence, first.paragraphLevel ?? 0);
		}
		if (isBulletMarkerSegment(first)) {
			// The native body can literally equal its marker. Use the established
			// marker-plus-body representation so legacy consumers skip only chrome.
			const marker = {
				text: first.text,
				style: structuredClone(
					carrier && isBulletMarkerSegment(carrier) ? carrier.style : first.style,
				),
				...inlineListParagraphMetadata(first),
			};
			for (const key of [
				'bulletInfo',
				'paragraphLevel',
				'paragraphProperties',
				'endParaRunProperties',
				'paragraphInsertionStyle',
			] as const) {
				delete first[key];
			}
			runs.unshift(marker);
			body.origins.unshift(identity);
		}
		if (position > 0) {
			segments.push({ text: '\n', style: {}, isParagraphBreak: true });
			origins.push(undefined);
		}
		segments.push(...runs);
		origins.push(...body.origins);
	}
	const textSegments = unchanged ? structuredClone(session.originalSegments) : segments;
	const element = session.element as PptxElement & PptxTextProperties;
	// A paragraph keeps its indents where Enter or a deletion moves it; one split off copies them.
	const paragraphIndents =
		unchanged || !element.paragraphIndents?.length
			? element.paragraphIndents
			: blocks.map((node) => ({
					...session.indents.get((node as HTMLElement).dataset.pptxListParagraph ?? ''),
				}));
	const snapshot: InlineTextEditSnapshot = {
		elementId: seed.elementId,
		text: text.join('\n'),
		textSegments,
		...(paragraphIndents ? { paragraphIndents } : {}),
	};
	const identities = blocks.map((node) => session.standIns.get(node) ?? node);
	recordInlineListProvenance(seed, root, snapshot, identities, origins, unchanged);
	return {
		kind: 'supported',
		snapshot,
		paragraphs: buildParagraphs(
			{ ...element, paragraphIndents } as PptxElement,
			undefined,
			textSegments,
			{
				preserveTrailingEmpty: true,
			},
		),
	};
}

/** Internal connected-editor read; the baseline must be a captured DOM snapshot. */
export function readInlineListNativeSnapshot(
	seed: InlineListSeed,
	root: HTMLElement,
	previous?: InlineTextEditSnapshot,
):
	| (Extract<InlineListReadResult, { kind: 'supported' }> & {
			paragraphSources: (number | null)[];
			hiddenSources: (number | null)[];
	  })
	| Extract<InlineListReadResult, { kind: 'unsupported' }> {
	const read = readInlineListSnapshot(seed, root);
	if (read.kind !== 'supported') return read;
	const provenance = readInlineListProvenance(read.snapshot, previous);
	return provenance
		? { ...read, ...provenance }
		: { kind: 'unsupported', reason: 'unknown-native-baseline', text: read.snapshot.text };
}
