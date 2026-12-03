import type { LayoutBlock, LayoutParagraph } from './input';

/** Applies a section's line pitch to its body, and to cells when the document requests it. */
export function applyLineGrid(
	blocks: LayoutBlock[],
	pitchPx: number,
	adjustTables: boolean,
): LayoutBlock[] {
	const paragraph = (source: LayoutParagraph): LayoutParagraph =>
		source.snapToGrid === false ? source : { ...source, lineGridPitchPx: pitchPx };
	const apply = (source: LayoutBlock): LayoutBlock => {
		if (source.kind === 'paragraph') return paragraph(source);
		if (!adjustTables) return source;
		return {
			...source,
			rows: source.rows.map((row) => ({
				...row,
				cells: row.cells.map((cell) => ({
					...cell,
					paragraphs: cell.paragraphs.map(paragraph),
					...(cell.blocks ? { blocks: cell.blocks.map(apply) } : {}),
				})),
			})),
		};
	};
	return blocks.map(apply);
}
