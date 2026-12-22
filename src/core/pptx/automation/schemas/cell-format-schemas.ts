import { z } from 'zod';

const target = {
	filePath: z.string().describe('Path to the PPTX file'),
	slideIndex: z.number().int().min(0).describe('Zero-based slide index'),
};

const line = {
	color: z
		.string()
		.regex(/^#[0-9A-Fa-f]{6}$/)
		.optional()
		.describe('Line colour, #RRGGBB'),
	weight: z.number().min(0).max(1584).optional().describe('Line weight in points'),
	none: z.boolean().optional().describe('True removes the line'),
};
const edge = z
	.object({
		...line,
		dash: z
			.enum([
				'solid',
				'dot',
				'dash',
				'lgDash',
				'dashDot',
				'lgDashDot',
				'lgDashDotDot',
				'sysDot',
				'sysDash',
				'sysDashDot',
				'sysDashDotDot',
			])
			.optional()
			.describe('Preset dash style'),
	})
	.optional();
const diagonal = z.object(line).optional();
const margin = z.number().min(0).max(4000).nullable().optional();

export const FormatTableCellsSchema = z.object({
	...target,
	elementId: z.string().describe('Table element ID'),
	cells: z
		.array(z.object({ row: z.number().int().min(0), col: z.number().int().min(0) }))
		.min(1)
		.max(10_000)
		.optional()
		.describe('Zero-based cells to format; every cell when left out'),
	borders: z
		.object({
			top: edge,
			bottom: edge,
			left: edge,
			right: edge,
			diagonalDown: diagonal,
			diagonalUp: diagonal,
		})
		.optional()
		.describe('Lines to set on each cell; a line left out is kept'),
	margins: z
		.object({ top: margin, bottom: margin, left: margin, right: margin })
		.optional()
		.describe('Cell margins in points; null returns one to the default'),
});

export const SetShapeAdjustmentsSchema = z.object({
	...target,
	elementId: z.string().describe('Shape or connector element ID'),
	adjustments: z
		.record(z.string(), z.number().min(-2147483648).max(2147483647))
		.describe(
			'Raw guide values by name, e.g. { "adj": 16667 }: lengths in 1/100000 of the shape, angles in 1/60000 degree',
		),
});
