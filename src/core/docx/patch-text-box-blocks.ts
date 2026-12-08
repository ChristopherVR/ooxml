// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes a text box's changed paragraphs and tables (`InlineImage.textBoxContent.blocks`) into
// its `w:txbxContent` through the body's block writer, so a merged field result inside a text box
// is saved. Only the blocks that changed are rewritten; the shape keeps its XML.
import { buildXml, elements, first } from '../xml/index';
import type { InlineImage, ParagraphStyleCatalog } from './model';
import type { RelationshipAllocator } from './relationship-allocator';
import { applyBlocks } from './write';
import { W_NS, WPS_NS } from './shape-parse';
import { isVmlShape, VML_NS } from './vml-placement';
import type { XmlDocument, XmlElement } from './xml';

/** Whether the text box content of `image` differs from the loaded `base`. */
export function textBoxBlocksChanged(image: InlineImage, base: InlineImage): boolean {
	const next = image.textBoxContent?.blocks;
	const previous = base.textBoxContent?.blocks;
	if (!next || !previous || next === previous) return false;
	// A simple box's ordinary text edit is handled by its existing writer. When only its nested
	// blocks changed (e.g. resolving revisions), preserve the tracked story instead.
	if (
		image.textBoxEditable &&
		JSON.stringify(image.textBoxText) !== JSON.stringify(base.textBoxText)
	)
		return false;
	return JSON.stringify(next) !== JSON.stringify(previous);
}

function textBoxContainer(drawing: XmlElement): XmlElement | undefined {
	if (drawing.namespaceURI === W_NS && drawing.localName === 'pict') {
		const shapes = elements(drawing).filter(isVmlShape);
		const shape = shapes.length === 1 ? shapes[0] : undefined;
		const box = shape && first(shape, 'textbox', VML_NS);
		return box && first(box, 'txbxContent', W_NS);
	}
	const box = drawing.getElementsByTagNameNS(WPS_NS, 'txbx')[0];
	return box && first(box, 'txbxContent', W_NS);
}

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

function fallbackStory(fallback: XmlElement): XmlElement | undefined {
	const vml = elements(fallback);
	return vml.length === 1 && vml[0]?.localName === 'pict' && vml[0]?.namespaceURI === W_NS
		? textBoxContainer(vml[0])
		: undefined;
}

function sameStory(
	alternate: XmlElement | undefined,
	content: XmlElement,
): alternate is XmlElement {
	return !!alternate && buildXml(alternate) === buildXml(content);
}

export function hasUnmatchedTextBoxFallback(doc: XmlDocument): boolean {
	for (const alternate of Array.from(doc.getElementsByTagNameNS(MC_NS, 'AlternateContent'))) {
		const fallback = first(alternate, 'Fallback', MC_NS);
		if (!fallback) continue;
		const choice = first(alternate, 'Choice', MC_NS);
		const drawing = choice && first(choice, 'drawing', W_NS);
		const content = drawing && textBoxContainer(drawing);
		if (content && !sameStory(fallbackStory(fallback), content)) return true;
	}
	return false;
}

/**
 * Rewrites a standalone native text box's changed blocks, leaving the source shape in place.
 * A byte-identical standalone VML fallback follows the same edits; unrelated fallbacks stay unsupported.
 */
export function patchTextBoxBlocks(
	doc: XmlDocument,
	drawing: XmlElement,
	container: XmlElement | undefined,
	image: InlineImage,
	base: InlineImage,
	allocator: RelationshipAllocator | undefined,
	styles?: ParagraphStyleCatalog,
): boolean {
	if (drawing.localName === 'pict' && container?.localName === 'AlternateContent') return false;
	const content = textBoxContainer(drawing);
	const blocks = image.textBoxContent?.blocks;
	const original = base.textBoxContent?.blocks;
	if (!content || !blocks || !original) return false;
	const fallback = container && first(container, 'Fallback', MC_NS);
	const alternateStory = fallback && fallbackStory(fallback);
	const sameAlternate = sameStory(alternateStory, content);
	applyBlocks(
		doc,
		content,
		blocks,
		original,
		allocator,
		Math.round(image.widthPx * 15),
		null,
		undefined,
		styles,
	);
	if (sameAlternate && alternateStory?.parentNode) {
		// Markup compatibility selects only one branch, so both views use the same nested revisions.
		alternateStory.parentNode.replaceChild(content.cloneNode(true), alternateStory);
	} else if (fallback) {
		container?.removeChild(fallback);
	}
	return true;
}
