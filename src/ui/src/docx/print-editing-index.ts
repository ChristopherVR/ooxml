import type { Node as DocumentNode } from 'prosemirror-model';
export interface PrintParagraphPosition {
	id: string;
	start: number;
	end: number;
}
interface CachedRenderedLine {
	line: HTMLElement;
	id: string;
	repeated: boolean;
	mergeOrigin: string | undefined;
	page: HTMLElement;
}

/** Index immutable editor documents and immutable page render roots independently. */
export class PrintEditingIndex {
	private doc: DocumentNode | undefined;
	private root: Element | null | undefined;
	private renderVersion: string | undefined;
	private paragraphs: PrintParagraphPosition[] = [];
	private positions = new Map<string, PrintParagraphPosition>();
	private byBlock = new Map<string, HTMLElement[]>();
	private byMerge = new Map<string, HTMLElement[]>();
	private lines: HTMLElement[] = [];
	private renderedLines: CachedRenderedLine[] = [];
	private pageLines = new Map<HTMLElement, HTMLElement[]>();
	private linePositions = new Map<HTMLElement, number>();
	constructor(private readonly pages: HTMLElement) {}
	update(doc: DocumentNode): void {
		const documentChanged = this.doc !== doc;
		let idsChanged = false;
		if (documentChanged) {
			const prevSize = this.positions.size;
			const prevPositions = this.positions;
			this.doc = doc;
			this.paragraphs = [];
			this.positions = new Map();
			doc.descendants((node, pos) => {
				if (node.type.name !== 'paragraph') return true;
				const paragraph = {
					id: String(node.attrs.id),
					start: pos + 1,
					end: pos + 1 + node.content.size,
				};
				this.paragraphs.push(paragraph);
				if (!this.positions.has(paragraph.id)) {
					this.positions.set(paragraph.id, paragraph);
					if (!prevPositions.has(paragraph.id)) idsChanged = true;
				}
				return false;
			});
			if (this.positions.size !== prevSize) idsChanged = true;
		}
		const root = this.pages.firstElementChild;
		const renderVersion = (root as HTMLElement | null)?.dataset.renderVersion;
		const renderChanged = root !== this.root || renderVersion !== this.renderVersion;
		if (!renderChanged && !idsChanged) return;
		if (renderChanged) {
			const nodes = this.pages.querySelectorAll<HTMLElement>('.dve-print-line[data-block-id]');
			this.renderedLines = [];
			for (let i = 0; i < nodes.length; i++) {
				const line = nodes[i]!;
				this.renderedLines.push({
					line,
					id: line.dataset.blockId!,
					// A repeated table header row is a copy of the row on its first page: the caret and
					// selection belong to that original, never to the copies drawn on later pages.
					repeated: Boolean(line.closest('[data-repeated="true"]')),
					mergeOrigin: line.closest<HTMLElement>('[data-merge-origin]')?.dataset.mergeOrigin,
					page: line.closest<HTMLElement>('.dve-print-page') ?? this.pages,
				});
			}
		}
		this.root = root;
		this.renderVersion = renderVersion;
		this.byBlock.clear();
		this.byMerge.clear();
		this.pageLines.clear();
		this.linePositions.clear();
		this.lines = [];
		for (let i = 0; i < this.renderedLines.length; i++) {
			const entry = this.renderedLines[i]!;
			if (!this.positions.has(entry.id)) continue;
			if (!entry.repeated) {
				const block = this.byBlock.get(entry.id) ?? [];
				block.push(entry.line);
				this.byBlock.set(entry.id, block);
				const owner = entry.mergeOrigin;
				if (owner) {
					const lines = this.byMerge.get(owner) ?? [];
					lines.push(entry.line);
					this.byMerge.set(owner, lines);
				}
			}
			const pageRows = this.pageLines.get(entry.page) ?? [];
			pageRows.push(entry.line);
			this.pageLines.set(entry.page, pageRows);
			this.linePositions.set(entry.line, this.lines.length);
			this.lines.push(entry.line);
		}
	}
	position(id: string, offset: number): number | undefined {
		const paragraph = this.positions.get(id);
		return paragraph
			? paragraph.start + Math.max(0, Math.min(offset, paragraph.end - paragraph.start))
			: undefined;
	}
	private firstEndingAtOrAfter(pos: number): number {
		let low = 0,
			high = this.paragraphs.length;
		while (low < high) {
			const mid = (low + high) >>> 1;
			if (this.paragraphs[mid]!.end < pos) low = mid + 1;
			else high = mid;
		}
		return low;
	}
	*between(from: number, to: number): Iterable<PrintParagraphPosition> {
		for (let i = this.firstEndingAtOrAfter(from); i < this.paragraphs.length; i++) {
			const paragraph = this.paragraphs[i]!;
			if (paragraph.start > to) break;
			yield paragraph;
		}
	}
	at(pos: number): PrintParagraphPosition | undefined {
		const paragraph = this.paragraphs[this.firstEndingAtOrAfter(pos)];
		return paragraph && paragraph.start <= pos ? paragraph : undefined;
	}
	block(id: string): readonly HTMLElement[] {
		return this.byBlock.get(id) ?? [];
	}
	has(line: HTMLElement): boolean {
		return this.linePositions.has(line);
	}
	cellLines(cell: Element): HTMLElement[] {
		return [...cell.querySelectorAll<HTMLElement>('.dve-print-line[data-block-id]')].filter(
			(line) => this.has(line),
		);
	}
	mergeLines(id: string): readonly HTMLElement[] {
		return this.byMerge.get(id) ?? [];
	}
	adjacent(line: HTMLElement, direction: number): HTMLElement {
		return this.lines[(this.linePositions.get(line) ?? -1) + direction] ?? line;
	}
	pageStep(line: HTMLElement, direction: number): HTMLElement {
		const page = line.closest<HTMLElement>('.dve-print-page') ?? this.pages;
		const pages = [...this.pageLines.keys()];
		return this.pageLines.get(pages[pages.indexOf(page) + direction]!)?.[0] ?? line;
	}
	nearest(x: number, y: number, cell?: HTMLElement): HTMLElement | undefined {
		const distance = (rect: DOMRect) =>
			Math.hypot(
				Math.max(rect.left - x, x - rect.right, 0),
				Math.max(rect.top - y, y - rect.bottom, 0),
			);
		// Blank space belongs to the cell under the pointer even when a neighbour's
		// text is closer. A vertical merge can have its text in a different row.
		let candidates: readonly HTMLElement[] = cell ? this.cellLines(cell) : [];
		if (!candidates.length && cell?.dataset.mergeOrigin)
			candidates = this.mergeLines(cell.dataset.mergeOrigin);
		if (!candidates.length) {
			let bestDistance = Infinity;
			for (const [page, lines] of this.pageLines) {
				const score = distance(page.getBoundingClientRect());
				if (score < bestDistance) {
					candidates = lines;
					bestDistance = score;
				}
			}
		}
		let best: HTMLElement | undefined;
		let bestDistance = Infinity;
		for (const line of candidates) {
			const score = distance(line.getBoundingClientRect());
			if (score < bestDistance) {
				best = line;
				bestDistance = score;
			}
		}
		return best;
	}

	clear(): void {
		this.doc = undefined;
		this.root = undefined;
		this.paragraphs = [];
		this.positions.clear();
		this.pageLines.clear();
		this.byBlock.clear();
		this.byMerge.clear();
		this.lines = [];
		this.renderedLines = [];
		this.linePositions.clear();
	}
}
