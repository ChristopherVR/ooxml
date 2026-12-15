import type { PptxElement, TextSegment, TextStyle } from '../../core/types';
import { getElementTextContent } from '../../core/utils/element-utils';
import { toParsedSegmentUnderlay } from '../../core/core/runtime/run-scoped-text-style';
import { isRenderedBulletMarker } from '../../core/utils/rendered-bullet-marker';
import type { PresentationFont, PresentationFontPort } from '../../../vba/run/presentation-font';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../../units/constants';
import { canInteractWithElement } from './element-locks';
import { textRunsStylePatch } from './text-runs-style-patch';
import { updateTextSegmentStyle } from './update-text-segment-style';

type Span = Parameters<PresentationFontPort['read']>[0];
type Key = keyof PresentationFont;
const fields = {
	bold: 'bold',
	italic: 'italic',
	underline: 'underline',
	family: 'fontFamily',
	size: 'fontSize',
} as const;
const keys = Object.keys(fields) as Key[];

function view(item: PptxElement, span: Span) {
	if (item.type !== 'shape' && item.type !== 'text') return;
	if (item.inheritedPlaceholderText !== undefined || item.linkedTxbxId !== undefined) return;
	const text = getElementTextContent(item);
	const { start, end } = span ?? { start: 0, end: text.length };
	if (
		text.length > 1_000_000 ||
		start < 0 ||
		end > text.length ||
		start >= end ||
		text.includes('\r') ||
		/[\uDC00-\uDFFF]/u.test(text.charAt(start)) ||
		/[\uDC00-\uDFFF]/u.test(text.charAt(end))
	)
		return;
	const segments: TextSegment[] = item.textSegments?.length
		? item.textSegments
		: [{ text, style: {} }];
	if (segments.length > 4096) return;
	let index = 0;
	for (const s of segments) {
		if (
			s.fieldType !== undefined ||
			s.fieldGuid !== undefined ||
			s.equationXml ||
			s.equationSourceXml ||
			s.rubyText !== undefined ||
			isRenderedBulletMarker(s) ||
			!text.startsWith(s.text, index)
		)
			return;
		index += s.text.length;
	}
	if (index !== text.length) return;
	return { item, text, segments, start, end };
}

function font(style: TextStyle): PresentationFont {
	return {
		bold: !!style.bold,
		italic: !!style.italic,
		underline: !!style.underline,
		...(style.fontFamily && { family: style.fontFamily }),
		size:
			style.fontSize === undefined
				? 18
				: Math.round(((style.fontSize * EMU_PER_PIXEL) / EMU_PER_POINT) * 100) / 100,
	};
}

function direct(style: TextStyle, base: TextStyle | undefined, key: Key) {
	const field = fields[key];
	return (
		style.authoredRunStyle?.[field] !== undefined ||
		(style[field] !== undefined &&
			style[field] !== base?.[field] &&
			(!style.inheritedRunStyle || style[field] !== style.inheritedRunStyle[field]))
	);
}

export function presentationFontRead(
	item: PptxElement,
	span: Span,
): ReturnType<PresentationFontPort['read']> | undefined {
	const current = view(item, span);
	if (!current) return;
	const { segments, start, end } = current;
	const base = current.item.textStyle;
	if (!span)
		return {
			first: font(base ?? {}),
			mixed: [],
			direct: keys.filter((key) => base?.[fields[key]] !== undefined),
		};
	let offset = 0;
	let first: PresentationFont | undefined;
	const underlay = toParsedSegmentUnderlay(base);
	const mixed = new Set<Key>();
	const authored = new Set<Key>();
	for (const run of segments) {
		const from = offset;
		offset += run.text.length;
		if (offset <= start || from >= end || !run.text || run.isLineBreak || run.isParagraphBreak)
			continue;
		const resolved = font({ ...(run.style.inheritedRunStyle ? underlay : base), ...run.style });
		first ??= resolved;
		for (const key of keys) {
			if (first[key] !== resolved[key]) mixed.add(key);
			if (direct(run.style, base, key)) authored.add(key);
		}
	}
	return first && { first, mixed: [...mixed], direct: [...authored] };
}

function stylePatch(patch: Partial<PresentationFont>): Partial<TextStyle> {
	if (patch.family !== undefined)
		return { fontFamily: patch.family, fontFamilyIsCascadeDefault: false };
	if (patch.size !== undefined) return { fontSize: (patch.size * EMU_PER_POINT) / EMU_PER_PIXEL };
	if (patch.underline !== undefined)
		return {
			underline: patch.underline,
			underlineStyle: patch.underline ? 'sng' : undefined,
			underlineExplicitNone: !patch.underline,
		};
	return patch.bold !== undefined ? { bold: patch.bold } : { italic: patch.italic };
}

/** Retain paragraph metadata only on the first fragment. Character attributes
 * including hyperlinks live on the style and accompany every split. */
function fragment(segment: TextSegment, start: number, end: number): TextSegment {
	const text = segment.text.slice(start, end);
	return start === 0 ? { ...segment, text } : { text, style: segment.style };
}

export function presentationFontPatch(
	item: PptxElement,
	span: Span,
	patch: Partial<PresentationFont>,
): Partial<PptxElement> | undefined {
	const current = view(item, span);
	if (!current || !canInteractWithElement(item, 'textEdit')) return;
	const { segments, start, end, text } = current;
	const target = current.item;
	const key = keys.find((k) => patch[k] !== undefined);
	if (!key) return;
	const updates = stylePatch(patch);
	if (!span) {
		// Impress shape properties change the defaults, leaving the authored
		// character overrides of a text cursor intact.
		const changes = textRunsStylePatch(target, updates);
		if (changes.textSegments)
			changes.textSegments = changes.textSegments.map((s, i) =>
				direct(segments[i]!.style, target.textStyle, key) ? segments[i]! : s,
			);
		return changes;
	}
	if (start === 0 && end === text.length) return textRunsStylePatch(target, updates);
	const next: TextSegment[] = [];
	let offset = 0;
	let changed = false;
	for (const segment of segments) {
		const from = offset;
		const len = segment.text.length;
		offset += len;
		if (offset <= start || from >= end || segment.isLineBreak || segment.isParagraphBreak || !len) {
			next.push(segment);
			continue;
		}
		const a = Math.max(0, start - from),
			b = Math.min(end - from, len);
		if (a) next.push(fragment(segment, 0, a));
		next.push(
			updateTextSegmentStyle(fragment(segment, a, b), updates, { inherited: target.textStyle }),
		);
		changed = true;
		if (b < len) next.push(fragment(segment, b, len));
	}
	if (!changed || next.length > 4096) return;
	return { textSegments: next };
}
