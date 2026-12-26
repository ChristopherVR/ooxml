/** The editor's paragraphs as `ooxml-core/proofing` reads them. Loaded with the first check. */
import { resolveRunFormatting, type DocumentModel } from 'ooxml-core/docx';
import type { ProofingParagraph, ProofingStretch } from 'ooxml-core/proofing';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { runOf } from './run-styles';

/** Runs of these scripts have a language of their own (`w:lang/@w:eastAsia`, `@w:bidi`). */
const EAST_ASIAN = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
const COMPLEX = /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Thai}\p{Script=Devanagari}]/u;

/** Marks in the text that show nothing: they do not cut a word in two. */
const INVISIBLE = new Set(['commentPoint', 'fieldMarker']);

type Catalogs = Pick<DocumentModel, 'characterStyles' | 'paragraphStyles'>;

/** One paragraph; positions count from its start. */
export function proofingParagraph(
	node: ProseMirrorNode,
	id: string,
	{ characterStyles, paragraphStyles }: Catalogs,
): ProofingParagraph {
	const stretches: ProofingStretch[] = [];
	node.descendants((child, at) => {
		if (INVISIBLE.has(child.type.name)) return false;
		if (!child.isText) {
			if (child.isLeaf || child.isAtom) stretches.push({ text: '', at, skip: true });
			return !child.isAtom;
		}
		// Word leaves tracked deletions out, and what is before and after them reads on.
		if (child.marks.some(({ type }) => type.name === 'deletion')) return false;
		const text = child.text!;
		const run = runOf(child);
		const format =
			run &&
			resolveRunFormatting(run, {
				runCatalog: characterStyles,
				paragraphCatalog: paragraphStyles,
				paragraphStyleId: node.attrs.style || undefined,
			});
		const language = EAST_ASIAN.test(text)
			? run?.eastAsiaLanguage
			: COMPLEX.test(text)
				? run?.bidiLanguage
				: undefined;
		stretches.push({
			text,
			at,
			language: language ?? format?.language,
			skip: Boolean(format?.noProof || format?.vanish),
		});
		return false;
	});
	return { id, stretches };
}

/** Keeps each paragraph while its node and the style catalogs stay the same objects. */
export class ProofingParagraphs {
	#styles: Catalogs | undefined;
	#read = new WeakMap<ProseMirrorNode, ProofingParagraph>();
	#places = new WeakMap<ProseMirrorNode, (readonly [ProseMirrorNode, number])[]>();

	/** The paragraphs of a document and where each starts, in order. */
	places(doc: ProseMirrorNode): readonly (readonly [ProseMirrorNode, number])[] {
		let places = this.#places.get(doc);
		if (!places) {
			places = [];
			const found = places;
			doc.descendants((node, at) => {
				if (!node.isTextblock) return !node.isAtom;
				found.push([node, at + 1]);
				return false;
			});
			this.#places.set(doc, places);
		}
		return places;
	}

	read(node: ProseMirrorNode, story: string, model: DocumentModel): ProofingParagraph {
		const styles = this.#styles;
		if (
			!styles ||
			styles.characterStyles !== model.characterStyles ||
			styles.paragraphStyles !== model.paragraphStyles
		) {
			this.#styles = model;
			this.#read = new WeakMap();
		}
		let paragraph = this.#read.get(node);
		if (!paragraph) {
			paragraph = proofingParagraph(node, `${story}:${node.attrs.id}`, model);
			this.#read.set(node, paragraph);
		}
		return paragraph;
	}
}
