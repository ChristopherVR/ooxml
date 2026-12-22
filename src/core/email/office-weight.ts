// How much a Word or PowerPoint file asks to be drawn, counted in what its reader made of it. The
// markup alone does not tell: a header is drawn on every page, the shapes of a master on every
// slide, and a converted file can repeat its cells and spaces.

import type { PptxPdfElement } from 'ooxml-core/pptx/pdf-export';
import type { Block, DocumentModel } from '../docx/model';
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
	/** Throws when this, drawn `times` times, passes the limits. */
	check(limits: DrawLimits, times = 1): void {
		if (this.items * times > limits.items || this.characters * times > limits.characters) tooMuch();
	}
}

function addBlocks(weight: Weight, blocks: readonly Block[]): void {
	for (const block of blocks) {
		if (block.type === 'paragraph') {
			weight.add(1 + block.runs.length / RUNS);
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

/** A Word document: its body once, and the largest header and footer of a section on every page. */
export class StoryWeight {
	#story = new Weight();
	constructor(
		model: DocumentModel,
		readonly limits: DrawLimits,
	) {
		const body = new Weight();
		addBlocks(body, model.blocks);
		for (const note of [...(model.footnotes ?? []), ...(model.endnotes ?? [])])
			addBlocks(body, note.blocks);
		body.check(limits);
		// Sections share their parts, so each is counted once.
		const seen = new Map<readonly Block[], Weight>();
		const largest = (slots: object | undefined): Weight => {
			const most = new Weight();
			for (const content of Object.values(slots ?? {}) as ({ blocks: Block[] } | undefined)[]) {
				if (!content) continue;
				let weight = seen.get(content.blocks);
				if (!weight) {
					seen.set(content.blocks, (weight = new Weight()));
					addBlocks(weight, content.blocks);
				}
				most.items = Math.max(most.items, weight.items);
				most.characters = Math.max(most.characters, weight.characters);
			}
			return most;
		};
		for (const { headers, footers } of model.sections ?? []) {
			const header = largest(headers);
			const footer = largest(footers);
			this.#story.items = Math.max(this.#story.items, header.items + footer.items);
			this.#story.characters = Math.max(
				this.#story.characters,
				header.characters + footer.characters,
			);
		}
	}
	/** Throws an `OfficeSizeError` when the headers and footers of `pages` pages are too much. */
	check(pages: number): void {
		this.#story.check(this.limits, pages);
	}
}

type PptxText = Pick<PptxPdfElement, 'text' | 'textSegments'>;

function addText(weight: Weight, { text, textSegments }: PptxText): void {
	if (!textSegments?.length) {
		weight.add(1, text?.length);
		return;
	}
	weight.add(1 + textSegments.length);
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
	constructor(readonly limits: DrawLimits) {}
	#add(elements: readonly PptxPdfElement[]): void {
		addShapes(this.#weight, elements);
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
