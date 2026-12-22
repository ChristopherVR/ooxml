// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Reads a source paragraph's inline content back into the slots the model's runs came from, and
// the position markers between them, so the writer can rebuild the paragraph without losing XML.
import { alternateFallbackText } from './alternate-text';
import { alternateContentDrawing } from './drawing-children';
import { isSdt, sdtContent } from './content-control';
import { customNoteReference } from './custom-note-mark';
import { isEquationElement } from './equation';
import { parseRuby } from './ruby';
import { isModeledFormFieldData } from './form-fields';
import { runFieldInstruction } from './field-runs';
import { annotationEdge } from './inline-annotations';
import { isAnnotationWrapper, isPositionMarker, type InlineMarker } from './inline-markers';
import { distinctRunSymbols, runPositionalTab, runSymbol } from './special-characters';
import { hasSpecialBreak, isCachedPageBreak, isModeledBreak, splitBreakRun } from './breaks';
import { isCommentReferenceRun } from './parse-revisions';
import { isCommentAnchorElement, isRevisionWrapperElement } from './write-revisions';
import { getW, isElement, named, type XmlElement } from './xml';

/**
 * One modeled run's source element, with the hyperlink or simple field that wrapped it (if any).
 * A simple field without a cached result has a slot with no element.
 */
export interface InlineSlot {
	element?: XmlElement;
	container?: XmlElement;
	/** The content controls inside `container` around the run, outermost first. */
	nested?: XmlElement[];
	/** The hyperlink or simple field inside a content control's content that wrapped the run. */
	wrapper?: XmlElement;
	/** The tracked change (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`) the run was read in. */
	revision?: XmlElement;
}

function nodeText(node: Node | string): string | null {
	return typeof node === 'string' ? node : node.textContent;
}

/** A run's own content is safe when it is plain text, a modeled break, or a lone picture. */
function runIsSafe(run: XmlElement): boolean {
	const content = Array.from(run.childNodes).filter(
		(child): child is XmlElement =>
			isElement(child) && !named(child, 'rPr') && !isCachedPageBreak(child),
	);
	const only = content.length === 1 ? content[0] : undefined;
	if (only && named(only, 'ruby')) return !!parseRuby(only);
	if (only && named(only, 'br') && isModeledBreak(only)) return true;
	if (customNoteReference(content)) return true;
	// Note references and a note's own number mark are modeled runs (see block-parser.ts).
	if (
		only &&
		['footnoteReference', 'endnoteReference', 'footnoteRef', 'endnoteRef'].some((name) =>
			named(only, name),
		)
	)
		return true;
	// A complex field's marker, with legacy form field data on a begin marker, or its instruction
	// text are modeled runs.
	if (only && named(only, 'fldChar')) {
		const type = getW(only, 'fldCharType') ?? '';
		// Indentation between the marker's tags is not content.
		const data = Array.from(only.childNodes).filter(
			(node) => isElement(node) || nodeText(node)?.trim(),
		);
		if (!data.length) return ['begin', 'separate', 'end'].includes(type);
		const [ffData] = data;
		// A field's private data (`w:fldData`, an EndNote citation) is kept from the source marker.
		return (
			type === 'begin' &&
			data.length === 1 &&
			isElement(ffData!) &&
			(isModeledFormFieldData(ffData) || named(ffData, 'fldData'))
		);
	}
	if (runFieldInstruction(content) !== undefined) return true;
	// One kind of symbol, or symbols each told apart by its character, and one kind of positional
	// tab per run, as the model holds them.
	if (runSymbol(content) === null && !distinctRunSymbols(content)) return false;
	if (runPositionalTab(content) === null) return false;
	const kinds = new Set<string>();
	for (const element of content) {
		if (element.localName === 'br' && hasSpecialBreak(element)) return false;
		if (element.localName === 'cr' && element.attributes.length > 0) return false;
		// A shape or text box Word wrote for old readers too: its `mc:Choice` drawing is the model.
		if (element.localName === 'AlternateContent') {
			// Or text for older readers, such as an emoji (alternate-text.ts).
			if (alternateFallbackText(element)) kinds.add('t');
			else if (!alternateContentDrawing(element)) return false;
			else kinds.add('drawing');
			continue;
		}
		const allowed = [
			't',
			'tab',
			'br',
			'cr',
			'noBreakHyphen',
			'softHyphen',
			'sym',
			'ptab',
			'delText',
			'drawing',
			'pict',
			'object',
		];
		if (!allowed.includes(element.localName)) return false;
		kinds.add(element.localName);
	}
	// A run is modeled as text or as a picture, never both.
	return !((kinds.has('drawing') || kinds.has('pict') || kinds.has('object')) && kinds.size > 1);
}

/**
 * Collects the slots and markers of `parent`'s children: the paragraph itself, or a container
 * (hyperlink, simple field or control content) or wrapper inside it, within the tracked change
 * `revision` if any. An inline content control is read at the paragraph's level or directly in
 * another one's content (`nested`, the controls inside `container`, outermost first); a hyperlink
 * or simple field in a control's content is the run's `wrapper`. `countNested` instead reads every
 * control inside a control as a container of its own, only to count its runs (see
 * nested-inline-controls.ts).
 */
function runsOf(
	parent: XmlElement,
	container: XmlElement | undefined,
	slots: InlineSlot[],
	markers: InlineMarker[],
	paragraph: XmlElement,
	revision?: XmlElement,
	nested: readonly XmlElement[] = [],
	wrapper?: XmlElement,
	countNested = false,
): boolean {
	const inContainer = {
		...(container && { container }),
		...(nested.length && { nested: [...nested] }),
		...(revision && { revision }),
	};
	const inSlot = { ...inContainer, ...(wrapper && { wrapper }) };
	// A marker goes back into the innermost control it was read in.
	const within = nested.at(-1) ?? container;
	const markerAt = { ...(within && { container: within }), ...(revision && { revision }) };
	for (const child of Array.from(parent.childNodes)) {
		if (!isElement(child)) {
			if ((child.nodeType === 3 || typeof child === 'string') && nodeText(child)?.trim())
				return false;
			continue;
		}
		if (parent === paragraph && named(child, 'pPr')) continue;
		if (isEquationElement(child)) {
			slots.push({ element: child, ...inSlot });
		} else if (named(child, 'r')) {
			// A comment's reference run is carried like a marker (comment-anchors-write.ts).
			if (isCommentReferenceRun(child))
				markers.push({ element: child, boundary: slots.length, ...markerAt });
			else
				// A page or column break beside other content is a run of its own in the model
				// (parse-revisions.ts), so each piece is a slot; the pieces replace the run.
				for (const piece of splitBreakRun(child)) {
					if (!runIsSafe(piece)) return false;
					slots.push({ element: piece, ...inSlot });
				}
		} else if (
			isPositionMarker(child) ||
			named(child, 'commentRangeStart') ||
			named(child, 'commentRangeEnd')
		) {
			markers.push({ element: child, boundary: slots.length, ...markerAt });
		} else if (named(child, 'smartTagPr') || named(child, 'customXmlPr')) {
			// An annotation wrapper's own properties, copied when the wrapper is restored.
			if (!isAnnotationWrapper(parent)) return false;
		} else if (isAnnotationWrapper(child)) {
			const edge = (side: 'start' | 'end') =>
				markers.push({
					element: annotationEdge(child),
					boundary: slots.length,
					annotation: { wrapper: child, edge: side },
					...markerAt,
				});
			edge('start');
			if (
				!runsOf(child, container, slots, markers, paragraph, revision, nested, wrapper, countNested)
			)
				return false;
			edge('end');
		} else if (
			isRevisionWrapperElement(child) &&
			(!container || (isSdt(container) && !wrapper) || (named(container, 'hyperlink') && !revision))
		) {
			if (
				!runsOf(child, container, slots, markers, paragraph, child, nested, undefined, countNested)
			)
				return false;
		} else if (isSdt(child) && (parent === paragraph || (countNested && isSdt(container)))) {
			const content = sdtContent(child);
			const before = slots.length;
			if (
				content &&
				!runsOf(content, child, slots, markers, paragraph, undefined, [], undefined, countNested)
			)
				return false;
			if (slots.length === before) slots.push({ container: child });
		} else if (isSdt(child) && container && parent === sdtContent(nested.at(-1) ?? container)) {
			// A control directly in a control's content, as Word nests them (no tracked change).
			const inner = [...nested, child];
			const content = sdtContent(child);
			const before = slots.length;
			if (content && !runsOf(content, container, slots, markers, paragraph, undefined, inner))
				return false;
			if (slots.length === before) slots.push({ container, nested: inner });
		} else if (
			(named(child, 'hyperlink') || named(child, 'fldSimple')) &&
			container &&
			isSdt(container) &&
			!wrapper
		) {
			const before = slots.length;
			if (
				!runsOf(child, container, slots, markers, paragraph, revision, nested, child, countNested)
			)
				return false;
			if (named(child, 'fldSimple') && slots.length === before)
				slots.push({ container, ...(nested.length && { nested: [...nested] }), wrapper: child });
		} else if ((named(child, 'hyperlink') || named(child, 'fldSimple')) && !container) {
			const before = slots.length;
			if (!runsOf(child, child, slots, markers, paragraph, revision, [], undefined, countNested))
				return false;
			// The parser shows a placeholder for a simple field without a cached result.
			if (named(child, 'fldSimple') && slots.length === before) slots.push({ container: child });
		} else if (!isCommentAnchorElement(child) || container) return false;
	}
	return true;
}

/**
 * Collects the paragraph's modeled runs in the same order the parser produced them, and the
 * position markers between them. Returns `undefined` when the paragraph holds inline content this
 * editor cannot safely regenerate. `w:pPr` is handled by the caller.
 */
export function collectInlineSlots(
	paragraph: XmlElement,
): { slots: InlineSlot[]; markers: InlineMarker[] } | undefined {
	const slots: InlineSlot[] = [];
	const markers: InlineMarker[] = [];
	return runsOf(paragraph, undefined, slots, markers, paragraph) ? { slots, markers } : undefined;
}

/**
 * The paragraph's run slots like `collectInlineSlots`, also reading inline content controls nested
 * in others. The writer cannot rebuild those (it writes one control per run); this only tells
 * which runs each top-level element holds.
 */
export function collectNestedInlineSlots(paragraph: XmlElement): InlineSlot[] | undefined {
	const slots: InlineSlot[] = [];
	return runsOf(paragraph, undefined, slots, [], paragraph, undefined, [], undefined, true)
		? slots
		: undefined;
}

/** Top-level paragraph children that `buildInlineContent` output replaces. */
export function replaceableInlineChildren(paragraph: XmlElement): XmlElement[] {
	return Array.from(paragraph.childNodes).filter(
		(child): child is XmlElement =>
			isElement(child) &&
			(isEquationElement(child) ||
				named(child, 'r') ||
				named(child, 'hyperlink') ||
				named(child, 'fldSimple') ||
				isSdt(child) ||
				isRevisionWrapperElement(child) ||
				isAnnotationWrapper(child) ||
				isPositionMarker(child) ||
				isCommentAnchorElement(child)),
	);
}
