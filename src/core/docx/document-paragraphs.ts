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

/** Apply the same format operation across the body, tables, headers, footers and notes. */
export function mapDocumentParagraphs(
	model: DocumentModel,
	map: (paragraph: Paragraph) => Paragraph,
): DocumentModel {
	const slots = <T extends object>(value: T): T =>
		Object.fromEntries(
			Object.entries(value as Record<string, { blocks: Block[] } | undefined>).map(
				([key, content]) => [
					key,
					content ? { ...content, blocks: mapBlockParagraphs(content.blocks, map) } : content,
				],
			),
		) as T;
	return {
		...model,
		blocks: mapBlockParagraphs(model.blocks, map),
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
							{ ...note, blocks: mapBlockParagraphs(note.blocks, map) },
						]),
					),
				}
			: {}),
		...(model.footnotes
			? {
					footnotes: model.footnotes.map((note) => ({
						...note,
						blocks: mapBlockParagraphs(note.blocks, map),
					})),
				}
			: {}),
		...(model.endnotes
			? {
					endnotes: model.endnotes.map((note) => ({
						...note,
						blocks: mapBlockParagraphs(note.blocks, map),
					})),
				}
			: {}),
	};
}

/** Editable revision stories, including direct Word text inside drawings. */
export function documentRevisionBlockLists(model: DocumentModel): Block[][] {
	const lists = new Set(documentBlockLists(model));
	for (const blocks of lists)
		for (const block of blocks) {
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
								textBoxContent: { ...content, blocks: mapBlockParagraphs(content.blocks, visit) },
							},
						}
					: run;
			}),
		};
	};
	return mapDocumentParagraphs(model, visit);
}
