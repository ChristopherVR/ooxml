import type { Block, DocumentModel, Paragraph } from './model';

/** All editable block lists, including section stories and notes. */
export function documentBlockLists(model: DocumentModel): Block[][] {
	return [
		model.blocks,
		...(model.sections ?? []).flatMap((section) =>
			[section.headers, section.footers].flatMap((slots) =>
				Object.values(slots ?? {}).flatMap((content) => (content ? [content.blocks] : [])),
			),
		),
		...Object.values(model.footnoteSeparators ?? {}).map((note) => note.blocks),
		...[...(model.footnotes ?? []), ...(model.endnotes ?? [])].map((note) => note.blocks),
	];
}

export function mapBlockParagraphs(
	blocks: Block[],
	map: (paragraph: Paragraph) => Paragraph,
): Block[] {
	return blocks.map((block) =>
		block.type === 'paragraph'
			? map(block)
			: {
					...block,
					rows: block.rows.map((row) =>
						row.map((cell) => ({ ...cell, paragraphs: cell.paragraphs.map(map) })),
					),
				},
	);
}

/**
 * {@link mapBlockParagraphs}, also through the tables nested in cells (`sourceBlocks`): a cell's
 * own paragraphs there are the mapped ones, matched by id.
 */
export function mapBlockParagraphsDeep(
	blocks: Block[],
	map: (paragraph: Paragraph) => Paragraph,
): Block[] {
	return blocks.map((block) => {
		if (block.type === 'paragraph') return map(block);
		return {
			...block,
			rows: block.rows.map((row) =>
				row.map((cell) => {
					const paragraphs = cell.paragraphs.map(map);
					if (!cell.sourceBlocks) return { ...cell, paragraphs };
					const byId = new Map(cell.paragraphs.map((item, index) => [item.id, paragraphs[index]!]));
					const sourceBlocks = cell.sourceBlocks.map((item) =>
						item.type === 'paragraph'
							? (byId.get(item.id) ?? item)
							: mapBlockParagraphsDeep([item], map)[0]!,
					);
					return { ...cell, paragraphs, sourceBlocks };
				}),
			),
		};
	});
}

/** Apply the same format operation across the body, tables, headers, footers and notes. */
export function mapDocumentParagraphs(
	model: DocumentModel,
	map: (paragraph: Paragraph) => Paragraph,
	mapBlocks: typeof mapBlockParagraphs = mapBlockParagraphs,
): DocumentModel {
	const slots = <T extends object>(value: T): T =>
		Object.fromEntries(
			Object.entries(value as Record<string, { blocks: Block[] } | undefined>).map(
				([key, content]) => [
					key,
					content ? { ...content, blocks: mapBlocks(content.blocks, map) } : content,
				],
			),
		) as T;
	return {
		...model,
		blocks: mapBlocks(model.blocks, map),
		...(model.sections
			? {
					sections: model.sections.map((section) => ({
						...section,
						...(section.headers ? { headers: slots(section.headers) } : {}),
						...(section.footers ? { footers: slots(section.footers) } : {}),
					})),
				}
			: {}),
		...(model.footnoteSeparators
			? {
					footnoteSeparators: Object.fromEntries(
						Object.entries(model.footnoteSeparators).map(([kind, note]) => [
							kind,
							{ ...note, blocks: mapBlocks(note.blocks, map) },
						]),
					),
				}
			: {}),
		...(model.footnotes
			? {
					footnotes: model.footnotes.map((note) => ({
						...note,
						blocks: mapBlocks(note.blocks, map),
					})),
				}
			: {}),
		...(model.endnotes
			? {
					endnotes: model.endnotes.map((note) => ({
						...note,
						blocks: mapBlocks(note.blocks, map),
					})),
				}
			: {}),
	};
}

/**
 * Editable revision stories, including direct Word text inside drawings, and the tables nested in
 * table cells (each cell's nested tables as one list; its own paragraphs are its table's).
 */
export function documentRevisionBlockLists(model: DocumentModel): Block[][] {
	const lists = new Set(documentBlockLists(model));
	for (const blocks of lists)
		for (const block of blocks) {
			if (block.type === 'table')
				for (const row of block.rows)
					for (const cell of row) {
						const nested = cell.sourceBlocks?.filter((item) => item.type === 'table');
						if (nested?.length) lists.add(nested);
					}
			const paragraphs =
				block.type === 'paragraph'
					? [block]
					: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs));
			for (const paragraph of paragraphs)
				for (const run of paragraph.runs)
					if (run.image?.textBoxContent) lists.add(run.image.textBoxContent.blocks);
		}
	return [...lists];
}

/** Map revised paragraphs and the nested stories they contain without changing drawing metadata. */
export function mapDocumentRevisionParagraphs(
	model: DocumentModel,
	map: (paragraph: Paragraph) => Paragraph,
): DocumentModel {
	const visit = (paragraph: Paragraph): Paragraph => {
		const edited = map(paragraph);
		if (!edited.runs.some((run) => run.image?.textBoxContent)) return edited;
		return {
			...edited,
			runs: edited.runs.map((run) => {
				const image = run.image;
				const content = image?.textBoxContent;
				return image && content
					? {
							...run,
							image: {
								...image,
								textBoxContent: {
									...content,
									blocks: mapBlockParagraphsDeep(content.blocks, visit),
								},
							},
						}
					: run;
			}),
		};
	};
	return mapDocumentParagraphs(model, visit, mapBlockParagraphsDeep);
}
