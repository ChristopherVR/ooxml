import type { TextRun } from '../model';
import type { DocxInk } from '../ink';
import type { Node as ProseMirrorNode, Schema } from 'prosemirror-model';

import { checkedTextEffects } from '../text-effect-data';
import { extraRunProperties } from './run-extra-mark';
import { applyMarkFormatting, linkFromMarks } from './run-mark-properties';
import { marksForRun } from './run-marks';
import { inlineRunProperties } from './inline-run-properties';
import { commentIdsFromNode } from './comment-anchors';

import { SOFT_HYPHEN } from '../special-characters';

/** A note reference's number in document order and its label in the document's number format. */
export type NoteNumberLookup = (
	kind: 'footnote' | 'endnote',
	id: string,
) => { number: number; label: string };

/** The properties of an inline object's run as its `format` attribute; null without any. */
const formatJson = (format: object) => (Object.keys(format).length ? JSON.stringify(format) : null);
const attributeJson = (value: object | undefined) => (value ? JSON.stringify(value) : null);

/** The image node's attributes that are the picture's own values, and those kept as JSON. */
const IMAGE_VALUES = [
	...['relId', 'partName', 'contentType', 'widthPx', 'heightPx', 'sourcePartName'],
	...[
		'altText',
		'title',
		'drawingId',
		'drawingName',
		'decorative',
		'hidden',
		'svgPartName',
		'unsupported',
	],
	...['textBoxEditable', 'textBoxBorder'],
] as const;
const IMAGE_OBJECTS = [
	...['placement', 'inlineEffectExtentPx', 'transform', 'pictureFill', 'effects', 'frameFill'],
	...['outline', 'geometry', 'picture3d', 'textBoxText', 'textBoxContent', 'diagram'],
	...['chart', 'payload', 'shape', 'ink', 'legacyInk', 'watermark'],
	...['pictureWatermark', 'signatureLine', 'webVideo'],
] as const;

export function runToInlineNodes(
	run: TextRun,
	schema: Schema,
	noteNumber?: NoteNumberLookup,
): ProseMirrorNode[] {
	if (run.ruby) {
		const { text: _text, ruby, ...format } = run;
		return [
			schema.node('ruby', {
				guide: ruby,
				format: formatJson(format),
			}),
		];
	}
	if (run.equation) {
		const { text: _text, equation, ...format } = run;
		return [
			schema.node('equation', {
				omml: equation.omml,
				display: equation.display,
				format: formatJson(format),
			}),
		];
	}
	if (run.break) {
		const { text: _text, break: kind, ...format } = run;
		return [
			schema.node('pageBreak', {
				kind,
				format: formatJson(format),
			}),
		];
	}
	if (run.fieldChar || run.fieldCode !== undefined) {
		const { text: _text, fieldChar, fieldCode, ...format } = run;
		return [
			schema.node('fieldMarker', {
				kind: fieldChar ?? 'code',
				code: fieldCode ?? null,
				format: formatJson(format),
			}),
		];
	}
	if (run.noteReference) {
		const { kind, id, customMark } = run.noteReference;
		const { text: _text, noteReference: _reference, ...format } = run;
		return [
			schema.node('noteReference', {
				kind,
				id,
				number: noteNumber?.(kind, id).number ?? 1,
				label: customMark ?? noteNumber?.(kind, id).label ?? null,
				customMark: customMark ?? null,
				format: formatJson(format),
			}),
		];
	}
	if (run.image) {
		const { text: _text, image, ...format } = run;
		const marks =
			run.link && !schema.nodes.image?.spec.attrs?.runFormat_bold
				? [
						schema.mark('link', {
							href: run.link.href ?? null,
							anchor: run.link.anchor ?? null,
							tooltip: run.link.tooltip ?? null,
							relationshipId: run.link.relationshipId ?? null,
						}),
					]
				: [];
		return [
			schema.node(
				'image',
				{
					format: formatJson(format),
					...Object.fromEntries(IMAGE_VALUES.map((key) => [key, image[key] ?? null])),
					...Object.fromEntries(IMAGE_OBJECTS.map((key) => [key, attributeJson(image[key])])),
					anchored: Boolean(image.anchored),
					vmlFloat: image.vmlFloat === true,
					vmlPicture: image.vmlPicture === true,
				},
				undefined,
				marks,
			),
		];
	}
	if (!run.text) {
		const point = schema.nodes.commentPoint;
		return point ? (run.commentIds ?? []).map((id) => point.create({ id })) : [];
	}
	// A mark can survive text splits and joins. Keep each literal character in a marked
	// piece so a mixed run's ordinals never become stale as the user edits the text.
	if (run.literalSoftHyphens && run.literalSoftHyphens !== true) {
		const { literalSoftHyphens, ...plain } = run;
		const nodes: ProseMirrorNode[] = [];
		const append = (part: TextRun) => nodes.push(...runToInlineNodes(part, schema));
		const literals = new Set(literalSoftHyphens);
		let start = 0;
		let ordinal = 0;
		for (
			let at = run.text.indexOf(SOFT_HYPHEN);
			at !== -1;
			at = run.text.indexOf(SOFT_HYPHEN, at + 1)
		) {
			if (!literals.has(ordinal++)) continue;
			if (at > start) append({ ...plain, text: run.text.slice(start, at) });
			append({ ...plain, text: SOFT_HYPHEN, literalSoftHyphens: true });
			start = at + 1;
		}
		if (start < run.text.length) append({ ...plain, text: run.text.slice(start) });
		return nodes;
	}
	const marks = marksForRun(run, schema);
	const { text: _text, ...format } = run;
	const hardBreak = schema.nodes.hardBreak;
	const breakNode = () =>
		hardBreak?.spec.attrs?.format
			? schema.node('hardBreak', {
					format: formatJson(format),
				})
			: schema.node('hardBreak', null, undefined, marks);
	return run.text
		.split(/(\n)/)
		.flatMap((piece) =>
			piece === '\n' ? [breakNode()] : piece ? [schema.text(piece, marks)] : [],
		);
}

function applyInlineFormat(run: TextRun, child: ProseMirrorNode): void {
	Object.assign(run, checkedTextEffects(inlineRunProperties(child)));
	// Imported atom attributes are the base; newly applied marks may explicitly turn them off.
	// Keep text revision context when an old formatting revision rides in the extra-properties mark.
	const marks: TextRun = { text: '', ...(run.revision ? { revision: run.revision } : {}) };
	applyMarkFormatting(marks, child);
	const { text: _text, ...properties } = marks;
	Object.assign(run, properties);
	const ids = commentIdsFromNode(child);
	if (ids.length) run.commentIds = ids;
	else delete run.commentIds;
}

/** A single source run, including inline atoms with their own properties and revisions. */
export function inlineNodeRun(child: ProseMirrorNode): TextRun | undefined {
	const runs: TextRun[] = [];
	appendInlineNode(runs, child);
	return runs[0];
}

export function appendInlineNode(runs: TextRun[], child: ProseMirrorNode): void {
	if (child.type.name === 'commentPoint') {
		const commentIds = commentIdsFromNode(child);
		if (commentIds.length) runs.push({ text: '', commentIds });
		return;
	}
	if (child.type.name === 'ruby') {
		const run: TextRun = { text: '', ruby: child.attrs.guide };
		applyInlineFormat(run, child);
		runs.push(run);
		return;
	}
	if (child.type.name === 'equation') {
		const run: TextRun = {
			text: '',
			equation: { omml: String(child.attrs.omml), display: Boolean(child.attrs.display) },
		};
		applyInlineFormat(run, child);
		runs.push(run);
		return;
	}
	if (child.type.name === 'pageBreak') {
		const run: TextRun = { text: '', break: child.attrs.kind === 'column' ? 'column' : 'page' };
		applyInlineFormat(run, child);
		runs.push(run);
		return;
	}
	if (child.type.name === 'fieldMarker') {
		const marker: TextRun =
			child.attrs.kind === 'code'
				? { text: '', fieldCode: String(child.attrs.code ?? '') }
				: { text: '', fieldChar: child.attrs.kind };
		applyInlineFormat(marker, child);
		runs.push(marker);
		return;
	}
	if (child.type.name === 'noteReference') {
		const reference: TextRun = {
			text: '',
			noteReference: {
				kind: child.attrs.kind === 'endnote' ? 'endnote' : 'footnote',
				id: String(child.attrs.id || ''),
				...(typeof child.attrs.customMark === 'string'
					? { customMark: child.attrs.customMark }
					: {}),
			},
		};
		applyInlineFormat(reference, child);
		runs.push(reference);
		return;
	}
	if (child.type.name === 'image') {
		const imageLink = linkFromMarks(child);
		const { attrs } = child;
		const values = (...keys: string[]) =>
			Object.fromEntries(keys.filter((key) => attrs[key]).map((key) => [key, attrs[key]]));
		const parsed = (...keys: string[]) =>
			Object.fromEntries(
				keys
					.filter((key) => typeof attrs[key] === 'string')
					.map((key) => [key, (key === 'ink' ? inkAttr : JSON.parse)(attrs[key])]),
			);
		runs.push({
			text: '',
			// Same key order as the parser's run: the writer compares an unchanged placeholder run by JSON.
			image: {
				relId: attrs.relId,
				partName: attrs.partName,
				contentType: attrs.contentType,
				...values('sourcePartName'),
				widthPx: attrs.widthPx,
				heightPx: attrs.heightPx,
				...values('altText', 'title', 'drawingId', 'drawingName', 'decorative', 'hidden'),
				...(attrs.anchored ? { anchored: true } : {}),
				...(attrs.vmlFloat === true ? { vmlFloat: true } : {}),
				...(attrs.vmlPicture === true ? { vmlPicture: true } : {}),
				...values('svgPartName'),
				...parsed('transform', 'inlineEffectExtentPx', 'pictureFill', 'effects', 'frameFill'),
				...parsed('outline', 'geometry', 'picture3d'),
				...values('unsupported'),
				...parsed('diagram', 'chart', 'payload', 'shape', 'ink', 'legacyInk', 'watermark'),
				...parsed('pictureWatermark', 'signatureLine', 'webVideo', 'placement', 'textBoxText'),
				...(attrs.textBoxEditable ? { textBoxEditable: true } : {}),
				...(attrs.textBoxEditable && attrs.textBoxBorder !== null
					? { textBoxBorder: Boolean(attrs.textBoxBorder) }
					: {}),
				...parsed('textBoxContent'),
			},
			...(imageLink && { link: imageLink }),
		});
		applyInlineFormat(runs.at(-1)!, child);
		return;
	}
	if (!child.isText && child.type.name !== 'hardBreak') return;
	const run: TextRun = { text: child.isText ? child.text || '' : '\n' };
	const link = linkFromMarks(child);
	if (link) run.link = link;
	if (!child.isText && child.type.spec.attrs?.format) applyInlineFormat(run, child);
	else applyMarkFormatting(run, child);
	const previous = runs.at(-1);
	const fields: (keyof TextRun)[] = [
		'bold',
		'italic',
		'underline',
		'strike',
		'highlight',
		'verticalAlign',
		'language',
		'eastAsiaLanguage',
		'bidiLanguage',
		'rtl',
		'fontFamily',
		'fontSize',
		'color',
		'style',
	];
	const sameRevision = JSON.stringify(previous?.revision) === JSON.stringify(run.revision);
	const sameComments = JSON.stringify(previous?.commentIds) === JSON.stringify(run.commentIds);
	const sameLink = JSON.stringify(previous?.link ?? null) === JSON.stringify(run.link ?? null);
	const sameExtra =
		JSON.stringify(previous && extraRunProperties(previous)) ===
		JSON.stringify(extraRunProperties(run));
	if (
		previous?.text &&
		!previous.break &&
		// A line break that clears floating objects keeps its own run (`TextRun.breakClear`).
		!previous.breakClear &&
		!run.breakClear &&
		!previous.image &&
		!previous.equation &&
		!previous.noteReference &&
		!previous.fieldChar &&
		previous.fieldCode === undefined &&
		JSON.stringify(previous.field) === JSON.stringify(run.field) &&
		JSON.stringify(previous.contentControl) === JSON.stringify(run.contentControl) &&
		JSON.stringify(previous.outerContentControls) === JSON.stringify(run.outerContentControls) &&
		sameRevision &&
		sameComments &&
		sameExtra &&
		sameLink &&
		fields.every((field) => previous[field] === run[field])
	)
		previous.text += run.text;
	else runs.push(run);
}

/**
 * Parsed ink attributes by text: the same object for unchanged ink, so the painters' caches keyed
 * by it hold across the edits of a session (a stroke drawn elsewhere re-reads every drawing).
 */
const inks = new Map<string, DocxInk>();
function inkAttr(text: string): DocxInk {
	const cached = inks.get(text);
	if (cached) return cached;
	if (inks.size >= 64) inks.delete(inks.keys().next().value as string);
	const ink = JSON.parse(text) as DocxInk;
	inks.set(text, ink);
	return ink;
}
