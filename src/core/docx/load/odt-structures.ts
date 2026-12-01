import type { Block, Paragraph, Table, TableCell } from '../model';
import type { NumberingCatalog, NumberingLevelDefinition } from '../numbering-model';
import type { ImportedDocument } from './import-document';
import { signedTwips, twips } from '../units';
import { ODF, attr, child, elements, lengthPx, type OdtStyles } from './odt-styles';

const NUMBER_FORMATS = new Map<string, NumberingLevelDefinition['numFmt']>([
	['1', 'decimal'],
	['a', 'lowerLetter'],
	['A', 'upperLetter'],
	['i', 'lowerRoman'],
	['I', 'upperRoman'],
]);

function positive(raw: string | undefined, fallback = 1): number {
	const count = Number(raw);
	return Number.isSafeInteger(count) && count > 0 ? count : fallback;
}

export class OdtStructures {
	private readonly numbering: NumberingCatalog = { abstractNums: {}, nums: {}, warnings: [] };
	private readonly listIds = new Map<string, number>();
	private readonly abstractIds = new Map<string, string>();
	private lastList: number | undefined;
	private nextList = 0;

	constructor(
		private readonly document: ImportedDocument,
		private readonly styles: OdtStyles,
		private readonly blocks: (nodes: Element[]) => Promise<Block[]>,
		private readonly charge: (amount: number) => void,
	) {}

	private listId(node: Element, name: string): number {
		let abstractNumId = this.abstractIds.get(name);
		if (!abstractNumId) {
			abstractNumId = String(this.abstractIds.size + 1);
			this.abstractIds.set(name, abstractNumId);
			const definition = this.styles.lists.get(name);
			const levels: Record<number, NumberingLevelDefinition> = {};
			for (const el of elements(definition)) {
				const level = positive(attr(el, ODF.text, 'level')) - 1;
				if (level >= 9 || el.namespaceURI !== ODF.text) continue;
				const format = attr(el, ODF.style, 'num-format');
				const prefix = attr(el, ODF.style, 'num-prefix') ?? '';
				const suffix = attr(el, ODF.style, 'num-suffix') ?? '';
				const numeric = el.localName === 'list-level-style-number';
				const displayed = Math.min(level + 1, positive(attr(el, ODF.text, 'display-levels')));
				const marker = Array.from(
					{ length: displayed },
					(_, index) => `%${level + 2 - displayed + index}`,
				).join('.');
				const properties = child(el, ODF.style, 'list-level-properties');
				const alignment = child(properties, ODF.style, 'list-level-label-alignment');
				const left = lengthPx(attr(alignment, ODF.fo, 'margin-left'));
				const firstLine = lengthPx(attr(alignment, ODF.fo, 'text-indent'));
				const tabStop = lengthPx(attr(alignment, ODF.text, 'list-tab-stop-position'));
				const follow = attr(alignment, ODF.text, 'label-followed-by');
				levels[level] = {
					level,
					start: Math.min(2147483647, positive(attr(el, ODF.text, 'start-value'))),
					numFmt: numeric ? (NUMBER_FORMATS.get(format ?? '1') ?? 'decimal') : 'bullet',
					lvlText: numeric
						? `${prefix}${marker}${suffix}`
						: (attr(el, ODF.text, 'bullet-char') ?? '\u2022'),
					...(left !== undefined && { indentLeftTwips: signedTwips(Math.round(left * 15)) }),
					...(firstLine !== undefined &&
						(firstLine < 0
							? { hangingTwips: twips(Math.round(-firstLine * 15)) }
							: { firstLineTwips: twips(Math.round(firstLine * 15)) })),
					...(tabStop !== undefined &&
						tabStop >= 0 && { tabStopTwips: twips(Math.round(tabStop * 15)) }),
					...(follow && {
						suffix: follow === 'space' ? 'space' : follow === 'nothing' ? 'none' : 'tab',
					}),
				};
			}
			for (let level = 0; level < 9; level++)
				levels[level] ??= { level, start: 1, numFmt: 'bullet', lvlText: '\u2022' };
			this.numbering.abstractNums[abstractNumId] = { id: abstractNumId, levels };
		}
		const continued = attr(node, ODF.text, 'continue-list');
		const previous = continued
			? this.listIds.get(continued)
			: attr(node, ODF.text, 'continue-numbering') === 'true'
				? this.lastList
				: undefined;
		const id = previous ?? ++this.nextList;
		this.numbering.nums[id] ??= { id: String(id), abstractNumId };
		const xmlId = attr(node, ODF.xml, 'id');
		if (xmlId) this.listIds.set(xmlId, id);
		this.lastList = id;
		this.document.model.numberingCatalog = this.numbering;
		return id;
	}

	async list(node: Element, level = 0, parent?: { id: number; name: string }): Promise<Block[]> {
		const name = attr(node, ODF.text, 'style-name') ?? parent?.name ?? '';
		let id = parent && name === parent.name ? parent.id : this.listId(node, name);
		const result: Block[] = [];
		for (const item of elements(node)) {
			if (item.namespaceURI !== ODF.text || !['list-header', 'list-item'].includes(item.localName))
				continue;
			this.charge(1);
			let first = item.localName === 'list-item';
			const restart = positive(attr(item, ODF.text, 'start-value'), 0);
			if (first && restart && restart <= 2147483647) {
				const { abstractNumId } = this.numbering.nums[id]!;
				id = ++this.nextList;
				this.numbering.nums[id] = {
					id: String(id),
					abstractNumId,
					levelOverrides: { [level]: { startOverride: restart } },
				};
				if (!parent) {
					this.lastList = id;
					const xmlId = attr(node, ODF.xml, 'id');
					if (xmlId) this.listIds.set(xmlId, id);
				}
			}
			for (const element of elements(item)) {
				if (element.namespaceURI === ODF.text && element.localName === 'list') {
					for (const block of await this.list(element, Math.min(8, level + 1), { id, name }))
						result.push(block);
					continue;
				}
				for (const block of await this.blocks([element])) {
					if (first && block.type === 'paragraph') {
						block.numbering = { numId: id, level };
						first = false;
					}
					result.push(block);
				}
			}
		}
		return result;
	}

	async table(node: Element): Promise<Table> {
		const table: Table = {
			type: 'table',
			id: this.document.id(),
			rows: [],
			structureEditable: true,
		};
		const vertical = new Map<number, { span: number; end: number }>();
		const readRows = async (parent: Element, header = false): Promise<void> => {
			for (const row of elements(parent)) {
				if (row.namespaceURI !== ODF.table) continue;
				if (['table-header-rows', 'table-rows', 'table-row-group'].includes(row.localName)) {
					await readRows(row, header || row.localName === 'table-header-rows');
					continue;
				}
				if (row.localName !== 'table-row') continue;
				const count = positive(attr(row, ODF.table, 'number-rows-repeated'));
				this.charge(count);
				const sourceCells = elements(row).filter(
					(el) =>
						el.namespaceURI === ODF.table &&
						(el.localName === 'table-cell' || el.localName === 'covered-table-cell'),
				);
				for (let i = 0; i < count; i++) {
					const rowIndex = table.rows.length;
					const cells: TableCell[] = [];
					let column = 0;
					let covered = 0;
					for (const el of sourceCells) {
						const count = positive(attr(el, ODF.table, 'number-columns-repeated'));
						this.charge(count);
						for (let j = 0; j < count; j++) {
							if (el.localName === 'covered-table-cell' && covered > 0) {
								covered--;
								continue;
							}
							const active = vertical.get(column);
							const continuation =
								el.localName === 'covered-table-cell' && active && rowIndex < active.end
									? active
									: undefined;
							const span =
								continuation?.span ??
								Math.min(63, positive(attr(el, ODF.table, 'number-columns-spanned')));
							const rowSpan = positive(attr(el, ODF.table, 'number-rows-spanned'));
							if (rowSpan > 1) vertical.set(column, { span, end: rowIndex + rowSpan });
							else if (!continuation) vertical.delete(column);
							const sourceBlocks = await this.blocks(elements(el));
							if (sourceBlocks.at(-1)?.type !== 'paragraph')
								sourceBlocks.push({
									type: 'paragraph',
									id: this.document.id(),
									runs: [{ text: '' }],
								});
							const paragraphs = sourceBlocks.filter(
								(block): block is Paragraph => block.type === 'paragraph',
							);
							cells.push({
								paragraphs,
								...(sourceBlocks.length &&
									sourceBlocks.some((block) => block.type === 'table') && { sourceBlocks }),
								...(span > 1 && { gridSpan: span }),
								...(continuation
									? { verticalMerge: 'continue' }
									: rowSpan > 1
										? { verticalMerge: 'restart' }
										: {}),
							});
							column += span;
							covered = span - 1;
						}
					}
					if (cells.length) {
						table.rows.push(cells);
						(table.rowProperties ??= []).push(header ? { header: true } : {});
					}
				}
			}
		};
		await readRows(node);
		const widths = table.rows.map((row) =>
			row.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), 0),
		);
		let width = 0;
		for (const count of widths) width = Math.max(width, count);
		for (const [index, row] of table.rows.entries()) {
			const extra = width - widths[index]!;
			if (!extra) continue;
			this.charge(1);
			row.push({
				paragraphs: [{ type: 'paragraph', id: this.document.id(), runs: [{ text: '' }] }],
				...(extra > 1 && { gridSpan: extra }),
			});
		}
		return table;
	}
}
