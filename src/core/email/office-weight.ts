// How much a Word or PowerPoint file asks to be drawn, counted in what its reader made of it. The
// markup alone does not tell: a header is drawn on every page, the shapes of a master on every
// slide, and a converted file can repeat its cells and spaces.

import type { PptxPdfElement } from 'ooxml-core/pptx/pdf-export';
import type { Block, DocumentModel } from '../docx/model';
import type { HeaderFooterContent, SectionProperties } from '../docx/section-model';
import { type OfficeSizeLimits, tooMuch } from './office-size';

type DrawLimits = Pick<OfficeSizeLimits, 'items' | 'characters'>;

/** Formatted runs that cost about as much as one more paragraph. */
const RUNS = 10;

class Weight {
	items = 0;
	characters = 0;
	add(items: number, characters = 0): void {
		this.items += items;
		this.characters += characters;
	}
	/** Keep the larger of each. */
	grow(items: number, characters: number): void {
		this.items = Math.max(this.items, items);
		this.characters = Math.max(this.characters, characters);
	}
	check(limits: DrawLimits): void {
		if (this.items > limits.items || this.characters > limits.characters) tooMuch();
	}
}

function addBlocks(weight: Weight, blocks: readonly Block[]): void {
	for (const block of blocks) {
		if (block.type === 'paragraph') {
			// The first run is the paragraph's own: the reader gives an empty paragraph one, too.
			weight.add(1 + Math.max(0, block.runs.length - 1) / RUNS);
			for (const run of block.runs) {
				weight.add(0, run.text.length);
				if (!run.image) continue;
				weight.add(1);
				if (run.image.textBoxContent) addBlocks(weight, run.image.textBoxContent.blocks);
			}
			continue;
		}
		for (const row of block.rows)
			for (const cell of row) {
				weight.add(1);
				addBlocks(weight, cell.sourceBlocks ?? cell.paragraphs);
			}
	}
}

type Slots = SectionProperties['headers'];

/**
 * A Word document: its body once, the header and footer of a section's first page once for each
 * section, and the largest of the others on every page.
 */
export class StoryWeight {
	#each = new Weight();
	#first = new Weight();
	#largestFirst = new Weight();
	/** Sections share their parts, so each is walked once. */
	#seen = new Map<readonly Block[], Weight>();
	constructor(
		model: DocumentModel,
		readonly limits: DrawLimits,
	) {
		const body = new Weight();
		addBlocks(body, model.blocks);
		for (const note of [...(model.footnotes ?? []), ...(model.endnotes ?? [])])
			addBlocks(body, note.blocks);
		body.check(limits);
		// A section without a first-page header or footer takes that of the section before.
		let header = new Weight();
		let footer = new Weight();
		for (const { headers, footers, titlePage } of model.sections ?? []) {
			const top = this.#largest(headers);
			const bottom = this.#largest(footers);
			this.#each.grow(top.items + bottom.items, top.characters + bottom.characters);
			if (headers?.first) header = this.#of(headers.first);
			if (footers?.first) footer = this.#of(footers.first);
			if (!titlePage) continue;
			const items = header.items + footer.items;
			const characters = header.characters + footer.characters;
			this.#first.add(items, characters);
			this.#largestFirst.grow(items, characters);
		}
	}
	#of({ blocks }: HeaderFooterContent): Weight {
		let weight = this.#seen.get(blocks);
		if (!weight) {
			this.#seen.set(blocks, (weight = new Weight()));
			addBlocks(weight, blocks);
		}
		return weight;
	}
	#largest(slots: Slots): Weight {
		const most = new Weight();
		for (const content of [slots?.default, slots?.even]) {
			if (!content) continue;
			const { items, characters } = this.#of(content);
			most.grow(items, characters);
		}
		return most;
	}
	/** Throws an `OfficeSizeError` when the headers and footers of `pages` pages are too much. */
	check(pages: number): void {
		const drawn = new Weight();
		const each = this.#each;
		const first = this.#first;
		const largest = this.#largestFirst;
		// No more first pages than pages: many sections can share one.
		drawn.add(
			each.items * pages + Math.min(first.items, largest.items * pages),
			each.characters * pages + Math.min(first.characters, largest.characters * pages),
		);
		drawn.check(this.limits);
	}
}

type PptxText = Pick<PptxPdfElement, 'text' | 'textSegments'>;

function addText(weight: Weight, { text, textSegments }: PptxText): void {
	if (!textSegments?.length) {
		weight.add(1, text?.length);
		return;
	}
	weight.add(1 + textSegments.length / RUNS);
	for (const segment of textSegments) weight.add(0, segment.text?.length);
}

function addShapes(weight: Weight, elements: readonly PptxPdfElement[]): void {
	for (const element of elements) {
		addText(weight, element);
		for (const row of element.tableData?.rows ?? [])
			for (const cell of row.cells) addText(weight, cell);
		for (const shape of element.smartArtData?.drawingShapes ?? []) addText(weight, shape);
		for (const series of element.chartData?.series ?? [])
			weight.add((series.values?.length ?? 0) / RUNS);
		if (element.children) addShapes(weight, element.children);
	}
}

/** The slides of a deck, whose shapes include those of their layout and master. */
export class DeckWeight {
	#weight = new Weight();
	#loaded = false;
	/** The limits of the whole deck, and those of one slide. */
	constructor(
		readonly limits: DrawLimits,
		readonly slideLimits: DrawLimits = limits,
	) {}
	#add(elements: readonly PptxPdfElement[]): void {
		const slide = new Weight();
		addShapes(slide, elements);
		slide.check(this.slideLimits);
		this.#weight.add(slide.items, slide.characters);
		this.#weight.check(this.limits);
	}
	/** Count a slide as soon as it is read. */
	loaded(elements: readonly PptxPdfElement[]): void {
		this.#loaded = true;
		this.#add(elements);
	}
	/** Count a slide before it is drawn, if its reader (of .odp files) did not report it. */
	drawn(elements: readonly PptxPdfElement[]): void {
		if (!this.#loaded) this.#add(elements);
	}
}
