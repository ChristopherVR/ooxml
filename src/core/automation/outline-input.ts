import { z } from 'zod';
import {
	CHART_TYPES,
	NUMBER_FORMATS,
	OUTLINE_LAYOUTS,
	OUTLINE_THEMES,
	outlineSlideProblem,
} from './outline-slide';

// The same bounded, JSON-only outlines reach the assistant's review cards and file tools.
// Rectangular tables have a real header row. A missing value belongs in an empty cell.
const text = z.string().max(20_000);
function table(rows: number, columns: number, length: number) {
	return z
		.array(z.array(z.string().max(length)).min(1).max(columns))
		.min(1)
		.max(rows)
		.refine(
			(cells) => cells.every((row) => row.length === cells[0]?.length),
			'Every table row needs the same number of columns',
		);
}

export const wordBlocks = z
	.array(
		z.discriminatedUnion('type', [
			z.strictObject({ type: z.enum(['title', 'paragraph']), text }),
			z.strictObject({
				type: z.literal('heading'),
				text,
				level: z.union([z.literal(1), z.literal(2), z.literal(3)]).optional(),
			}),
			z.strictObject({
				type: z.enum(['bullets', 'numbered']),
				items: z.array(text).min(1).max(2000),
			}),
			z.strictObject({ type: z.literal('table'), rows: table(200, 20, 2000) }),
		]),
	)
	.min(1)
	.max(2000)
	.refine(
		(blocks) =>
			blocks.reduce((count, block) => count + ('items' in block ? block.items.length : 1), 0) <=
			2000,
		'A Word draft can contain up to 2000 blocks, counting each list item',
	);

const cell = z.union([text, z.number(), z.boolean(), z.null()]);
export const workbookSheets = z
	.array(
		z.strictObject({
			name: z.string().min(1).max(31),
			rows: z.array(z.array(cell).max(16_384)).max(100_000),
		}),
	)
	.min(1)
	.max(50)
	.refine((sheets) => {
		let filled = 0;
		for (const sheet of sheets)
			for (const row of sheet.rows)
				for (const value of row)
					if (value !== null && value !== '' && ++filled > 100_000) return false;
		return true;
	}, 'A workbook draft can contain up to 100000 filled cells');

const label = z.string().min(1).max(120).regex(/\S/u);
const words = (max: number) => z.string().min(1).max(max).regex(/\S/u);
const chart = z.strictObject({
	type: z.enum(CHART_TYPES),
	stacked: z.boolean().describe('Stack the series of a bar, column or area chart').optional(),
	categories: z.array(label).min(1).max(24),
	series: z
		.array(z.strictObject({ name: label, values: z.array(z.number()).min(1).max(24) }))
		.min(1)
		.max(6),
	format: z
		.enum(NUMBER_FORMATS)
		.describe('percent shows 42 as 42%, fraction shows 0.42 as 42%')
		.optional(),
	currency: words(4).describe('Symbol before currency amounts, default $').optional(),
	scale: z
		.enum(['thousands', 'millions'])
		.describe('Show full values as K or M, such as 4200000 as 4.2M')
		.optional(),
	highlight: label
		.describe('The one series, or category of a single series, to emphasise')
		.optional(),
});

export const presentationTheme = z.enum(OUTLINE_THEMES);

export const presentationSlides = z
	.array(
		z
			.strictObject({
				layout: z
					.enum(OUTLINE_LAYOUTS)
					.describe('Chosen from the content when omitted. Set section or closing where needed')
					.optional(),
				title: z.string().max(500),
				subtitle: words(300).describe('Cover, section or closing slides only').optional(),
				byline: words(160).describe('Author, date or contact, on a cover or closing').optional(),
				bullets: z.array(z.string().max(2000)).max(30).optional(),
				notes: text.optional(),
				table: table(10, 6, 160).optional(),
				chart: chart.optional(),
				columns: z
					.array(z.strictObject({ heading: words(80), bullets: z.array(words(240)).min(1).max(6) }))
					.length(2)
					.describe('Two columns to compare')
					.optional(),
				figures: z
					.array(
						z.strictObject({
							value: words(16).describe('The number with its unit, such as $4.2M'),
							label: words(80),
							detail: words(140).optional(),
						}),
					)
					.min(1)
					.max(4)
					.describe('Key figures in large type')
					.optional(),
				quote: z.strictObject({ text: words(400), attribution: words(160).optional() }).optional(),
				steps: z
					.array(
						z.strictObject({
							title: words(60),
							detail: words(160).optional(),
							when: words(24).describe('Date or period, for a timeline').optional(),
						}),
					)
					.min(3)
					.max(6)
					.describe('A process or timeline')
					.optional(),
			})
			.superRefine((slide, context) => {
				const message = outlineSlideProblem(slide);
				if (message) context.addIssue({ code: 'custom', message });
			}),
	)
	.min(1)
	.max(200);

export const processSteps = z
	.array(
		z
			.string()
			.min(1)
			.max(60)
			.regex(/\S/u)
			.regex(/^[^\r\n]+$/u),
	)
	.min(2)
	.max(12);

const name = z.string().max(256).optional();
const draft = z.discriminatedUnion('type', [
	z.strictObject({ type: z.literal('docx'), name, blocks: wordBlocks }),
	z.strictObject({ type: z.literal('xlsx'), name, sheets: workbookSheets }),
	z.strictObject({
		type: z.literal('pptx'),
		name,
		theme: presentationTheme.optional(),
		slides: presentationSlides,
	}),
	z.strictObject({ type: z.literal('vsdx'), name, steps: processSteps }),
]);

/** Check the assistant's proposed file before offering it for approval. No bytes are written. */
export function validateDocumentDraft(input: unknown): void {
	const result = draft.safeParse(input);
	if (!result.success) {
		const first = result.error.issues[0]!;
		throw new Error(
			`Invalid document draft at ${first.path.join('.') || 'file'}: ${first.message}`,
		);
	}
}
