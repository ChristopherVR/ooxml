// Building block gallery controls (`w:docPartList`, ECMA-376 Part 1, 17.5.2.12): which building
// blocks one offers, and a building block's content placed inside it.
import { child, controlProperties } from '../content-control';
import type { ContentControl } from '../content-control-model';
import { glossaryEntryKey, type GlossaryEntry } from '../glossary-document';
import type { Block } from '../model';
import { getW, WORD_NS } from '../xml';
import { chainOf, withChain } from './chains';
import { freshControls } from './environment';

/** A gallery's name in a control's `w:docPartGallery`, by its `ST_DocPartGallery` value. */
const GALLERIES: Readonly<Record<string, string>> = {
	docParts: 'Quick Parts',
	autoTxt: 'AutoText',
	coverPg: 'Cover Pages',
	eq: 'Equations',
	hdrs: 'Headers',
	ftrs: 'Footers',
	pgNum: 'Page Numbers',
	pgNumT: 'Page Numbers (Top of Page)',
	pgNumB: 'Page Numbers (Bottom of Page)',
	pgNumMargins: 'Page Numbers (Margins)',
	tbls: 'Tables',
	tblOfContents: 'Table of Contents',
	watermarks: 'Watermarks',
	txtBox: 'Text Boxes',
	bib: 'Bibliographies',
	custQuickParts: 'Custom Quick Parts',
	custAutoTxt: 'Custom AutoText',
	custCoverPg: 'Custom Cover Pages',
	custEq: 'Custom Equations',
	custHdrs: 'Custom Headers',
	custFtrs: 'Custom Footers',
	custPgNum: 'Custom Page Numbers',
	custPgNumT: 'Custom Page Numbers (Top of Page)',
	custPgNumB: 'Custom Page Numbers (Bottom of Page)',
	custPgNumMargins: 'Custom Page Numbers (Margins)',
	custTbls: 'Custom Tables',
	custTblOfContents: 'Custom Table of Contents',
	custWatermarks: 'Custom Watermarks',
	custTxtBox: 'Custom Text Boxes',
	custBib: 'Custom Bibliographies',
	custom1: 'Custom 1',
	custom2: 'Custom 2',
	custom3: 'Custom 3',
	custom4: 'Custom 4',
	custom5: 'Custom 5',
};

/** The galleries a control can name, as `w:docPartGallery` holds them. */
export const galleryNames: readonly string[] = Object.values(GALLERIES);

/** The gallery a control names (Quick Parts when it names none), and its category when it has one. */
export function controlGallery(control: ContentControl): { gallery: string; category?: string } {
	if (control.gallery !== undefined)
		return {
			gallery: control.gallery,
			...(control.galleryCategory && { category: control.galleryCategory }),
		};
	const list = child(controlProperties(control), 'docPartList', WORD_NS);
	const value = (local: string) => {
		const element = child(list, local, WORD_NS);
		return (element && getW(element, 'val')) || undefined;
	};
	const category = value('docPartCategory');
	return { gallery: value('docPartGallery') ?? GALLERIES.docParts!, ...(category && { category }) };
}

/**
 * The entries of `lists` that `control` offers, in order: those of its gallery and category that
 * hold something. One that an earlier list has too is offered once.
 */
export function galleryEntries(
	control: ContentControl,
	...lists: (readonly GlossaryEntry[])[]
): GlossaryEntry[] {
	const { gallery, category } = controlGallery(control);
	const seen = new Set<string>();
	const offered = lists.flatMap((list) => {
		// Two entries of one list can share a name: both are offered.
		const own = list.filter((entry) => !seen.has(glossaryEntryKey(entry)));
		for (const entry of own) seen.add(glossaryEntryKey(entry));
		return own;
	});
	return offered.filter((entry) => {
		const [first, ...others] = entry.blocks;
		return (
			(entry.gallery === gallery || GALLERIES[entry.gallery] === gallery) &&
			(category === undefined || entry.category === category) &&
			(others.length > 0 ||
				first?.type === 'table' ||
				Boolean(first?.runs.some((run) => run.text || Object.keys(run).length > 1)))
		);
	});
}

/**
 * `blocks`, a copy of a building block, inside the controls `around` (outermost first): on the runs
 * of its one paragraph when `inline`, else on the blocks. The controls it holds get new ids, which
 * are added to `used`.
 */
export function blocksInControls(
	blocks: readonly Block[],
	around: readonly ContentControl[],
	inline: boolean,
	used: Set<string>,
): Block[] {
	return freshControls(blocks, { used }, () => false).map((block) => {
		if (!inline) return withChain(block, [...around, ...chainOf(block)]);
		if (block.type === 'table') return block;
		// The paragraph's own control has no place in a line of text: its content is inserted.
		return withChain(
			{ ...block, runs: block.runs.map((run) => withChain(run, [...around, ...chainOf(run)])) },
			[],
		);
	});
}
