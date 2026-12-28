// Page settings of a drawing that give its connectors no room: a space between lines too small to
// add to a number must not keep the search for a free place going, in an edit or while dragging.
import JSZip from 'jszip';
import { editVsdx, parseVsdx, type VisioEdit } from '../../../visio';
import { cell, fixture, rectangle, row, section, shape } from '../../../visio/test-fixtures';
import {
	loadConnectorPreviews,
	visioConnectorMovePreviews,
} from '../../../visio/ui/connector-preview';
import type { SecurityCase } from '../case';

const PAGES = 'visio/pages/pages.xml';
const page = { pageId: '0' };

/** The cells of Visio's Dynamic connector that this editor looks for. */
const connector = shape(
	'5',
	cell('PinX', 1.5, 'GUARD((BeginX+EndX)/2)') +
		cell('PinY', 1.5, 'GUARD((BeginY+EndY)/2)') +
		cell('Width', 1, 'GUARD(EndX-BeginX)') +
		cell('Height', -1, 'GUARD(EndY-BeginY)') +
		cell('LocPinX', 0.5, 'GUARD(Width*0.5)') +
		cell('LocPinY', -0.5, 'GUARD(Height*0.5)') +
		cell('Angle', 0, 'GUARD(0DA)') +
		cell('FlipX', 0, 'GUARD(FALSE)') +
		cell('FlipY', 0, 'GUARD(FALSE)') +
		cell('BeginX', 1) +
		cell('BeginY', 2) +
		cell('EndX', 2) +
		cell('EndY', 1) +
		cell('ObjType', 2) +
		section(
			'Geometry',
			cell('NoFill', 1) +
				row(1, 'MoveTo', cell('X', 0) + cell('Y', 0)) +
				row(2, 'LineTo', cell('X', 0) + cell('Y', -1)) +
				row(3, 'LineTo', cell('X', 1) + cell('Y', -1)),
		),
	'Type="Shape"',
);

/** Four boxes and four lines from point to point whose upright runs share one gap. */
async function crowded(): Promise<Uint8Array> {
	const edits: VisioEdit[] = [];
	const boxes = [
		[1.5, 2, 1],
		[6, 5, 0],
		[1.5, 3.2, 1],
		[6, 6.2, 0],
	].map(([x, y, side], index) =>
		shape(
			String(index + 1),
			cell('PinX', x!) +
				cell('PinY', y!) +
				cell('Width', 1) +
				cell('Height', 1) +
				cell('LocPinX', 0.5, 'Width*0.5') +
				cell('LocPinY', 0.5, 'Height*0.5') +
				cell('ObjType', 1) +
				cell('EventXFMod', 0) +
				section(
					'Connection',
					row(0, 'Connection', cell('X', side!, `Width*${side}`) + cell('Y', 0.5, 'Height*0.5')),
				) +
				rectangle,
			'Type="Shape"',
		),
	);
	for (const [index, [begin, end]] of ['12', '34', '14', '32'].entries()) {
		const line = { ...page, shapeId: String(index + 5) };
		edits.push({ type: 'insert-master-instance', ...line, masterId: '4', x: 3.5, y: 4 });
		edits.push({ type: 'glue-connector', ...line, endpoint: 'begin', target: begin!, point: 0 });
		edits.push({ type: 'glue-connector', ...line, endpoint: 'end', target: end!, point: 0 });
	}
	const { bytes } = await editVsdx(
		await fixture({
			masters: [{ id: '4', shapes: connector }],
			pages: [
				{
					id: '0',
					contents: `<Shapes>${boxes.join('')}</Shapes>`,
					pageCells: cell('LineAdjustFrom', 1) + cell('LineToLineX', 0.2),
				},
			],
		}),
		edits,
	);
	const zip = await JSZip.loadAsync(bytes);
	const pages = await zip.file(PAGES)!.async('string');
	zip.file(PAGES, pages.replace(/(<Cell N="LineToLineX" V=")0.2"/, '$11E-300"'));
	return zip.generateAsync({ type: 'uint8array' });
}

export const cases: SecurityCase[] = [
	{
		name: 'a shape moves on a page whose space between lines is next to nothing',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const bytes = await crowded();
			const moved = await editVsdx(bytes, [
				{ type: 'move-shape', ...page, shapeId: '4', x: 6.2, y: 6.4 },
			]);
			const { shapes } = (await parseVsdx(moved.bytes)).pages[0]!;
			return { shapes: shapes.length };
		},
		expected: { shapes: 8 },
	},
	{
		name: 'dragging a shape previews its lines on a page whose space between lines is next to nothing',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const model = await parseVsdx(await crowded());
			await loadConnectorPreviews();
			const previews = visioConnectorMovePreviews(model.pages[0]!, new Set(['4']), {
				x: 0.2,
				y: 0.2,
			});
			return { lines: previews.length };
		},
		expected: { lines: 2 },
	},
];
