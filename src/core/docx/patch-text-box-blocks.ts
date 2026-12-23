// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes a text box's changed paragraphs and tables (`InlineImage.textBoxContent.blocks`) into
// its `w:txbxContent` through the body's block writer, so a merged field result inside a text box
// is saved. Only the blocks that changed are rewritten; the shape keeps its XML.
import { elements, first } from '../xml/index';
import type { InlineImage, ParagraphStyleCatalog } from './model';
import type { RelationshipAllocator } from './relationship-allocator';
import { applyBlocks } from './write';
import { wordArtPaintEquals } from '../drawingml/word-art';
import { groupNode } from './write-group-members';
import type { ShapeSpec } from './shape-model';
import { W_NS, WPS_NS } from './shape-parse';
import { storyKey, type RelationshipResolver } from './text-box-story-ids';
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
	// So does a new WordArt style: its blocks only show it, without what the source has besides.
	const [style, prior] = [image.textBoxContent?.wordArt, base.textBoxContent?.wordArt];
	if (image.textBoxEditable && style && prior && !wordArtPaintEquals(style, prior)) return false;
	return JSON.stringify(next) !== JSON.stringify(previous);
}

function textBoxContainer(drawing: XmlElement): XmlElement | undefined {
	if (drawing.namespaceURI === W_NS && drawing.localName === 'pict') {
		// The model holds the story of the first shape (`parseVmlTextBox`).
		const shape = elements(drawing).find(isVmlShape);
		const box = shape && first(shape, 'textbox', VML_NS);
		return box && first(box, 'txbxContent', W_NS);
	}
	const box = drawing.getElementsByTagNameNS(WPS_NS, 'txbx')[0];
	return box && first(box, 'txbxContent', W_NS);
}

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

function fallbackStory(fallback: XmlElement): XmlElement | undefined {
	const [pict, ...others] = elements(fallback);
	if (others.length || pict?.localName !== 'pict' || pict.namespaceURI !== W_NS) return undefined;
	// Shapes beside the text box are no copy of the one drawing.
	return elements(pict).filter(isVmlShape).length === 1 ? textBoxContainer(pict) : undefined;
}

/** Word gives the fallback copy its own bookmark, paragraph and relationship ids, so compare
 * without them. */
function sameStory(
	alternate: XmlElement | undefined,
	content: XmlElement,
	resolve?: RelationshipResolver,
): alternate is XmlElement {
	return !!alternate && storyKey(alternate, resolve) === storyKey(content, resolve);
}

/** Whether a text box in `doc` has a fallback story that is not its Choice story; `resolve`
 * describes the part's relationship ids (see `storyKey`). */
export function hasUnmatchedTextBoxFallback(
	doc: XmlDocument,
	resolve?: RelationshipResolver,
): boolean {
	for (const alternate of Array.from(doc.getElementsByTagNameNS(MC_NS, 'AlternateContent'))) {
		const fallback = first(alternate, 'Fallback', MC_NS);
		if (!fallback) continue;
		const choice = first(alternate, 'Choice', MC_NS);
		const drawing = choice && first(choice, 'drawing', W_NS);
		const content = drawing && textBoxContainer(drawing);
		if (content && !sameStory(fallbackStory(fallback), content, resolve)) return true;
	}
	return false;
}

/** Rewrites the changed story. The containing run synchronizes matching alternate stories. */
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
		allocator?.blockCopies,
		styles,
	);
	return true;
}

/** Apply only the rich stories to the source members. Return the original
 * artwork with those stories accounted for, so unrelated edits still go
 * through the group writer. */
export function patchGroupStories(
	doc: XmlDocument,
	drawing: XmlElement,
	before: ShapeSpec,
	after: ShapeSpec,
	allocator: RelationshipAllocator | undefined,
	styles?: ParagraphStyleCatalog,
): ShapeSpec {
	const root = drawing.localName === 'pict' ? first(drawing, 'group', VML_NS) : groupNode(drawing);
	if (!root) return before;
	function patch(parent: XmlElement, base: ShapeSpec, next: ShapeSpec): ShapeSpec {
		if (!base.groupChildren || !next.groupChildren || base.groupChildren === next.groupChildren)
			return base;
		const byIndex = new Map(next.groupChildren.map((child) => [child.sourceIndex, child]));
		const nodes = elements(parent);
		let changed = false;
		const groupChildren = base.groupChildren.map((old) => {
			if (old.sourceIndex === undefined || !old.shape) return old;
			const member = byIndex.get(old.sourceIndex);
			const node = nodes[old.sourceIndex];
			if (!node || !member?.shape) return old;
			const shape = patch(node, old.shape, member.shape);
			const original = old.textBoxContent?.blocks;
			const content = member.textBoxContent;
			if (
				!original ||
				!content ||
				original === content.blocks ||
				JSON.stringify(original) === JSON.stringify(content.blocks)
			) {
				if (shape === old.shape) return old;
				changed = true;
				return { ...old, shape };
			}
			const box = isVmlShape(node) ? first(node, 'textbox', VML_NS) : first(node, 'txbx', WPS_NS);
			const story = box && first(box, 'txbxContent', W_NS);
			if (!story) throw new Error('Missing source text box in drawing group.');
			applyBlocks(
				doc,
				story,
				content.blocks,
				original,
				allocator,
				Math.round(member.widthPx * 15),
				null,
				allocator?.blockCopies,
				styles,
			);
			changed = true;
			return {
				...old,
				shape: member.shape.text ? { ...shape, text: member.shape.text } : shape,
				textBoxContent: { ...old.textBoxContent, blocks: content.blocks },
			};
		});
		return changed ? { ...base, groupChildren } : base;
	}
	return patch(root, before, after);
}
