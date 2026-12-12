/**
 * In-place editing for an embedded nested PowerPoint presentation
 * (`PowerPoint.Show.12` / `.pptx` OLE payload).
 *
 * Full round-trip: the nested deck's bytes are loaded through core's own
 * `PptxHandler` (the same loader every top-level `.pptx` uses), so every
 * text-bearing shape on every slide is a real, addressable edit target, not
 * a fixed "first shape" slot. An edit sets one shape's plain text and
 * re-saves through the SAME `PptxHandler.save`, so the nested deck's own
 * save pipeline (layout, rels, content types) runs exactly as it would for
 * a standalone file. `ole-edit-api.ts` wraps `writeOleNestedDeckElementText`'s
 * output back into the OWNING OLE object's embedding via
 * `replaceOleEmbedding`. Replace File (`replaceOleFile`) remains available
 * for any edit this does not cover (reordering slides, non-text shapes,
 * layout changes).
 *
 * @module ole-nested-deck-editor
 */
import { diffText } from '../../../text/text-diff';
import { editSegmentsText, segmentsPlainText } from '../../editor/render/segments-text-edit';
import type { PptxHandler } from '../PptxHandler';
import { isTemplateElementId } from './group-ops';
import type { PptxElement, PptxSlide, ShapePptxElement, TextPptxElement } from '../types';

/** One text-bearing shape on a nested slide, addressable for editing. */
export interface OleNestedDeckTextElement {
	elementId: string;
	text: string;
}

/** One nested slide's full text-element inventory. */
export interface OleNestedDeckSlideDetail {
	index: number;
	elements: OleNestedDeckTextElement[];
}

type TextBearingElement = TextPptxElement | ShapePptxElement;

function isTextBearingElement(el: PptxElement): el is TextBearingElement {
	return (el.type === 'text' || el.type === 'shape') && !isTemplateElementId(el.id);
}

function shapeText(el: TextBearingElement): string {
	return el.textSegments?.length ? segmentsPlainText(el.textSegments) : (el.text ?? '');
}

/** Every text-bearing shape on a slide, recursing into groups (document order). */
function collectTextBearingElements(elements: PptxElement[]): TextBearingElement[] {
	const result: TextBearingElement[] = [];
	for (const el of elements) {
		if (isTextBearingElement(el)) {
			result.push(el);
		}
		if (el.type === 'group' && el.children) {
			result.push(...collectTextBearingElements(el.children));
		}
	}
	return result;
}

/** Find a text-bearing shape by id, recursing into groups. */
function findTextBearingElementById(
	elements: PptxElement[],
	elementId: string,
): TextBearingElement | undefined {
	for (const el of elements) {
		if (isTextBearingElement(el) && el.id === elementId) {
			return el;
		}
		if (el.type === 'group' && el.children) {
			const found = findTextBearingElementById(el.children, elementId);
			if (found) {
				return found;
			}
		}
	}
	return undefined;
}

/** Load an embedded nested deck's bytes into a real `PptxHandler` for full editing. */
async function loadNestedDeck(
	pptxBytes: Uint8Array,
): Promise<{ handler: PptxHandler; slides: PptxSlide[] } | undefined> {
	let handler: PptxHandler | undefined;
	try {
		// Imported lazily: a static import here closes a cycle (utils barrel ->
		// this module -> PptxHandler -> runtime save mixins -> utils barrel) that
		// left `SMART_ART_DEFINITION_PARTS` undefined at module-evaluation time
		// for any consumer whose import graph entered through the runtime.
		const { PptxHandler } = await import('../PptxHandler');
		handler = new PptxHandler();
		const data = await handler.load(new Uint8Array(pptxBytes).buffer);
		return { handler, slides: data.slides };
	} catch {
		handler?.dispose();
		return undefined;
	}
}

/**
 * Read every slide's full text-element inventory from an embedded nested
 * deck: each slide's index and every text-bearing shape's id + current
 * plain text (in document order, including shapes inside groups). Returns
 * `undefined` when the bytes cannot be loaded as a presentation.
 */
export async function readOleNestedDeckDetail(
	pptxBytes: Uint8Array,
): Promise<OleNestedDeckSlideDetail[] | undefined> {
	const loaded = await loadNestedDeck(pptxBytes);
	if (!loaded) {
		return undefined;
	}
	try {
		return loaded.slides.map((slide, index) => ({
			index,
			elements: collectTextBearingElements(slide.elements).map((el) => ({
				elementId: el.id,
				text: shapeText(el),
			})),
		}));
	} finally {
		loaded.handler.dispose();
	}
}

/**
 * The plain text of every text-bearing shape on the nested deck's FIRST
 * slide, in document order. Used to regenerate the OLE object's preview
 * image after an edit (`ole-content-preview-raster.ts`'s
 * `renderOleDeckPreviewPng`) so the thumbnail reflects the actual current
 * content rather than a placeholder.
 */
export async function readOleNestedDeckFirstSlideTextLines(
	pptxBytes: Uint8Array,
): Promise<string[]> {
	const elements = (await readOleNestedDeckDetail(pptxBytes))?.[0]?.elements ?? [];
	const lines = elements.map((el) => el.text.trim()).filter(Boolean);
	return lines.length > 0 ? lines : ['Embedded presentation'];
}

/**
 * Replace ONE text-bearing shape's plain text (found by slide index +
 * element id, recursing into groups) and re-save the nested deck through
 * its own save pipeline. Leave atomic fields and equations to the full
 * editor. A refused edit always returns the original bytes.
 */
export async function writeOleNestedDeckElementText(
	pptxBytes: Uint8Array,
	slideIndex: number,
	elementId: string,
	text: string,
): Promise<Uint8Array> {
	const loaded = await loadNestedDeck(pptxBytes);
	if (!loaded) return pptxBytes;
	try {
		const slide = loaded.slides[slideIndex];
		const target = slide ? findTextBearingElementById(slide.elements, elementId) : undefined;
		if (!slide || !target || loaded.handler.requiresPresentationCopy()) return pptxBytes;
		if (loaded.handler.getVbaDescriptor()?.suspicious) return pptxBytes;
		const previous = shapeText(target);
		if (previous === text) return pptxBytes;
		let runs = target.textSegments;
		if (runs?.length) {
			if (runs.some((run) => run.fieldType != null || run.fieldGuid || run.equationXml))
				return pptxBytes;
			// Apply from the end so each original offset still points to its run.
			const edits = diffText(previous, text);
			let current = previous;
			for (const edit of edits.reverse()) {
				const prefix = current.slice(0, edit.fromStart) + text.slice(edit.toStart, edit.toEnd);
				current = prefix + current.slice(edit.fromEnd);
				runs = editSegmentsText(runs, current, Array.from(prefix).length);
			}
			target.textSegments = runs;
		}
		target.text = text;
		slide.isDirty = true;
		return await loaded.handler.save(loaded.slides);
	} catch {
		return pptxBytes;
	} finally {
		loaded.handler.dispose();
	}
}
