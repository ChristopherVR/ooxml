import { buildXml, elements, first } from '../xml/index';
import { annotationIdAllocator } from './annotation-ids';
import { plainParagraphEditable } from './paragraph-text';
import { paragraphText } from './paragraph-text';
import {
	adoptFallbackIds,
	bookmarkIdOrder,
	storyKey,
	type RelationshipResolver,
} from './text-box-story-ids';
import { patchParagraphText } from './write-comment-text';
import { named, WORD_NS, type XmlElement } from './xml';

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** Each outer story owns any nested drawings, including their compatibility branches. */
function stories(root: XmlElement): XmlElement[] {
	const found: XmlElement[] = [];
	const stack = elements(root).reverse();
	while (stack.length) {
		const child = stack.pop()!;
		if (named(child, 'txbxContent')) found.push(child);
		else {
			const children = elements(child);
			for (let i = children.length - 1; i >= 0; i--) stack.push(children[i]!);
		}
	}
	return found;
}

function plainParagraphs(story: XmlElement) {
	if (!elements(story).every((child) => plainParagraphEditable(child))) return;
	return Array.from(story.getElementsByTagNameNS(WORD_NS, 'p')) as XmlElement[];
}

function conflict(): never {
	throw new Error(
		'The legacy and modern versions of this text box differ. Saving this edit could discard alternate content.',
	);
}

/** Hold the pre-edit correspondence across both in-place edits and a rebuilt drawing.
 * Never discard a fallback bitmap, group, or another producer's alternate story. `resolve`
 * describes the part's relationship ids, so a fallback whose hyperlinks or pictures use their own
 * ids to the same targets still counts as the same story. */
export function captureTextBoxFallback(
	container: XmlElement | undefined,
	resolve?: RelationshipResolver,
) {
	if (container?.localName !== 'AlternateContent') return;
	const choice = first(container, 'Choice', MC_NS);
	const fallback = first(container, 'Fallback', MC_NS);
	if (!choice || !fallback) return;
	const legacy = stories(fallback);
	const before = stories(choice).map((story) => ({
		xml: buildXml(story),
		key: storyKey(story, resolve),
		bookmarkIds: bookmarkIdOrder(story),
		lines: plainParagraphs(story)?.map(paragraphText),
	}));
	if (!before.length) return;
	// New fallback bookmarks share the writer's id counter for this part (annotation-ids.ts).
	const nextId = annotationIdAllocator(container.ownerDocument!, []);
	// A fallback without a story of its own cannot follow a text edit, and old readers would show
	// the text as it was: drop it once the text changes rather than keep stale content.
	if (!legacy.length)
		return () => {
			const after = stories(choice);
			if (
				after.length !== before.length ||
				after.some((story, index) => buildXml(story) !== before[index]!.xml)
			)
				fallback.parentNode?.removeChild(fallback);
		};
	return () => {
		const after = stories(choice);
		if (after.length !== before.length) conflict();
		for (const [index, story] of after.entries()) {
			const original = before[index]!;
			const xml = buildXml(story);
			if (xml === original.xml) continue;
			const alternate = legacy[index];
			if (legacy.length !== before.length || !alternate?.parentNode) conflict();
			const oldXml = buildXml(alternate);
			if (oldXml === xml) continue;
			if (oldXml === original.xml) {
				alternate.parentNode.replaceChild(story.cloneNode(true), alternate);
				continue;
			}
			// Word gives the fallback copy its own bookmark, paragraph and relationship ids: when that is the only
			// difference, the fallback follows the edited story and keeps its ids.
			const oldKey = storyKey(alternate, resolve);
			if (oldKey === storyKey(story, resolve)) continue;
			if (oldKey === original.key) {
				const copy = story.cloneNode(true) as XmlElement;
				adoptFallbackIds(copy, alternate, original.bookmarkIds, nextId, resolve);
				alternate.parentNode.replaceChild(copy, alternate);
				continue;
			}
			// Independent run splits, paragraph ids and direct formatting are common.
			// Only patch equivalent plain paragraphs, keeping the fallback's own markup.
			const source = original.lines;
			const target = plainParagraphs(alternate);
			const edited = plainParagraphs(story);
			if (
				!source ||
				!target ||
				!edited ||
				source.length !== target.length ||
				source.length !== edited.length ||
				target.some((p, i) => paragraphText(p) !== source[i])
			)
				conflict();
			for (const [i, paragraph] of target.entries()) {
				const value = paragraphText(edited[i]!);
				if (value !== source[i]) patchParagraphText(paragraph, value);
			}
		}
	};
}
