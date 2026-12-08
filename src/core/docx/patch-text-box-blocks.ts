// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes a text box's changed paragraphs and tables (`InlineImage.textBoxContent.blocks`) into
// its `w:txbxContent` through the body's block writer, so a merged field result inside a text box
// is saved. Only the blocks that changed are rewritten; the shape keeps its XML.
import { elements, first } from '../xml/index';
import type { InlineImage, ParagraphStyleCatalog } from './model';
import type { RelationshipAllocator } from './relationship-allocator';
import { applyBlocks } from './write';
import { W_NS, WPS_NS } from './shape-parse';
import { isVmlShape, VML_NS } from './vml-placement';
import { isElement, type XmlDocument, type XmlElement } from './xml';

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

/**
 * Rewrites a standalone native text box's changed blocks, leaving the source shape in place.
 * A DrawingML box's VML fallback is removed rather than left stale. A standalone VML box stays VML.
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
	if (container?.localName === 'AlternateContent')
		for (const child of Array.from(container.childNodes))
			if (isElement(child) && child.localName === 'Fallback') container.removeChild(child);
	return true;
}
