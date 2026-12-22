import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';

/**
 * A resize by its size holds the pin; a resize by a handle with the anchor in the middle of a shape
 * whose local pin is its centre holds the same point. Both must save the same cells, give the same
 * notices and refuse the same formulas.
 */
interface Drawing {
	/** Formulas of the resized shape's transform cells. */
	cells?: Record<string, string>;
	/** More cells and sections of the resized shape. */
	rows?: string;
	/** The resized shape is saved with these values instead. */
	values?: Record<string, number>;
	/** Other shapes of the page. */
	shapes?: string;
	/** Cells of the page's own sheet, kept in the pages part. */
	page?: string;
	/** Shapes of a second page. */
	second?: string;
	document?: string;
	height?: number;
}
const user = (name: string, value: number, formula = '') =>
	`<Row N="${name}"><Cell N="Value" V="${value}" U="IN"${formula ? ` F="${formula}"` : ''}/></Row>`;
const users = (...rows: string[]) => section('User', rows.join(''));
const size = { PinX: 3, PinY: 3, Width: 2, Height: 1, LocPinX: 1, LocPinY: 0.5 };
const sheet = (formulas: Record<string, string> = {}, values: Record<string, number> = {}) =>
	Object.entries({ ...size, ...values })
		.map(([name, number]) =>
			cell(
				name,
				number,
				formulas[name] ??
					(name === 'LocPinX' ? 'Width*0.5' : name === 'LocPinY' ? 'Height*0.5' : ''),
			),
		)
		.join('');
const other = (rows: string, id = '2') => shape(id, sheet() + rows + rectangle);
const drawing = (item: Drawing) =>
	fixture({
		document: item.document ?? '',
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', sheet(item.cells, item.values) + (item.rows ?? '') + rectangle)}${item.shapes ?? ''}</Shapes>`,
				pageCells: item.page ?? '',
			},
			{ id: '1', contents: `<Shapes>${item.second ?? other('', '1')}</Shapes>` },
		],
	});
type Anchor = { x: 0 | 0.5 | 1; y: 0 | 0.5 | 1 };
async function resize(item: Drawing, anchor?: Anchor) {
	const bytes = await drawing(item);
	const before = bytes.slice();
	const edit: VisioEdit = {
		type: 'resize-shape',
		pageId: '0',
		shapeId: '1',
		width: 4,
		height: item.height ?? 1,
		...(anchor ? { anchor } : {}),
	};
	try {
		const saved = await editVsdx(bytes, [edit]);
		const zip = await JSZip.loadAsync(saved.bytes);
		const parts = ['pages/page1', 'pages/page2', 'pages/pages', 'document'].map((name) =>
			zip.file(`visio/${name}.xml`)!.async('string'),
		);
		return {
			parts: await Promise.all(parts),
			notices: saved.diagnostics
				.filter(({ code }) => code.startsWith('FORMULA_'))
				.map(({ code, message }) => `${code} ${/value of (\S+ on shape \S+)/.exec(message)?.[1]}`),
		};
	} catch (error) {
		expect(bytes).toEqual(before);
		return { refused: (error as { code?: string }).code };
	}
}
const stale = (name: string, owner: string) => `FORMULA_STALE ${name} on shape ${owner}`;
/** `saved` is text the saved drawing must hold. */
type Outcome = { saved: string[]; notices?: string[] } | { refused: string };
const value = (number: number, formula: string) => `V="${number}" U="IN" F="${formula}"`;

const table: [string, Drawing, Outcome][] = [
	['a constant size', {}, { saved: ['N="Width" V="4"', 'N="LocPinX" V="2" F="Width*0.5"'] }],
	[
		'a reader on the page sheet',
		{ page: users(user('P', 2, 'Sheet.1!Width')) },
		{ saved: [value(4, 'Sheet.1!Width')] },
	],
	[
		'a chain from the page sheet back to the page',
		{
			page: users(user('P', 2, 'Sheet.1!Width')),
			shapes: other(users(user('Q', 3, 'ThePage!User.P+1 IN'))),
		},
		{ saved: [value(4, 'Sheet.1!Width'), value(5, 'ThePage!User.P+1 IN')] },
	],
	[
		'a reader on another page',
		{ second: other(users(user('R', 4, 'Pages[Page 1]!Sheet.1!Width*2')), '1') },
		{ saved: [value(8, 'Pages[Page 1]!Sheet.1!Width*2')] },
	],
	[
		'a reader on the document sheet',
		{
			document: `<DocumentSheet>${users(user('D', 2, 'Pages[Page 1]!Sheet.1!Width'))}</DocumentSheet>`,
		},
		{ saved: [value(4, 'Pages[Page 1]!Sheet.1!Width')] },
	],
	[
		'a computed INDIRECT in another shape',
		{
			shapes: other(
				users(user('I', 2, 'INDIRECT(&quot;Sheet.&quot;&amp;1&amp;&quot;!Width&quot;)')),
			),
		},
		{ saved: [value(4, 'INDIRECT(&quot;Sheet.&quot;&amp;1&amp;&quot;!Width&quot;)')] },
	],
	[
		'a lookup this editor cannot run',
		{ shapes: other(users(user('C', 2, 'CONTAINERSHEETREF(1)!Width*1'))) },
		{
			saved: [value(2, 'CONTAINERSHEETREF(1)!Width*1')],
			notices: [stale('User.C', '2')],
		},
	],
	[
		'a DEPENDSON reader',
		{ shapes: other(users(user('C', 2, 'DEPENDSON(Sheet.1!Width)+2 IN'))) },
		{
			saved: [value(2, 'DEPENDSON(Sheet.1!Width)+2 IN')],
			notices: [stale('User.C', '2')],
		},
	],
	[
		'a size from a lookup, with a reader',
		{
			cells: { Width: 'IF(CONTAINERCOUNT()&gt;9,1,2)' },
			page: users(user('P', 2, 'Sheet.1!Width')),
			shapes: other(users(user('C', 2, 'CONTAINERSHEETREF(1)!Width*1'))),
		},
		{
			saved: ['N="Width" V="4"/>', value(4, 'Sheet.1!Width')],
			notices: [stale('User.C', '2')],
		},
	],
	[
		'a size from the page sheet',
		{
			cells: { Width: 'ThePage!User.P*1' },
			page: users(user('P', 2)),
			rows: users(user('Twice', 4, 'Width*2')),
		},
		{ saved: ['N="Width" V="4"/>', value(8, 'Width*2')] },
	],
	[
		'a size from a missing cell',
		{ cells: { Width: 'Sheet.2!User.Gone*1' }, page: users(user('P', 2, 'Sheet.1!Width')) },
		{ saved: ['N="Width" V="4"/>', value(4, 'Sheet.1!Width')] },
	],
	[
		'a guarded pin that does not read the size',
		{ cells: { PinX: 'GUARD(ThePage!User.P+1 IN)' }, page: users(user('P', 2)) },
		{ saved: ['N="PinX" V="3" F="GUARD(ThePage!User.P+1 IN)"'] },
	],
	[
		'a guarded pin that follows the size',
		{ cells: { PinX: 'GUARD(Width*1.5)' } },
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	[
		'a guarded pin whose value cannot be proven',
		{
			cells: { PinX: 'GUARD(DEPENDSON(User.Z)+Width*1.5)' },
			rows: users(user('Z', 0)),
		},
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	[
		'a guarded pin that reads a value that cannot be proven',
		{
			cells: { PinX: 'GUARD(User.A)' },
			rows: users(user('Z', 0), user('A', 3, 'DEPENDSON(User.Z)+Width*1.5')),
		},
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	[
		'a pin from a lookup',
		{ cells: { PinY: 'IF(CONTAINERCOUNT()&gt;9,Width,3 IN)' } },
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	[
		'a height from a lookup that stays',
		{ cells: { Height: 'IF(CONTAINERCOUNT()&gt;9,Width,1 IN)' } },
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	[
		'a pin computed by INDIRECT from the size',
		{ cells: { PinX: 'GUARD(INDIRECT(&quot;Wid&quot;&amp;&quot;th&quot;)*1.5)' } },
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	[
		'a pin computed by INDIRECT from a cell that stays',
		{ cells: { PinX: 'GUARD(INDIRECT(&quot;Hei&quot;&amp;&quot;ght&quot;)*3)' } },
		{ saved: ['N="PinX" V="3" F="GUARD(INDIRECT(&quot;Hei&quot;&amp;&quot;ght&quot;)*3)"'] },
	],
	[
		'a pin with a nested GUARD that reads the page and the size',
		{
			cells: { PinX: 'GUARD(ThePage!User.P)+Width*0.5' },
			page: users(user('P', 2)),
		},
		{ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' },
	],
	['a guarded size', { cells: { Width: 'GUARD(2 IN)' } }, { refused: 'EDIT_PROTECTED_CELL' }],
	[
		'a size with limits',
		{ cells: { Width: 'BOUND(2 IN,0,FALSE,0 IN,9 IN)' } },
		{ saved: ['N="Width" V="4" F="BOUND(4IN,0,FALSE,0 IN,9 IN)"', 'V="2" F="Width*0.5"'] },
	],
	[
		'a size with a limit that the resize meets',
		{ cells: { Width: 'BOUND(2 IN,0,FALSE,0 IN,3 IN)' } },
		{ saved: ['N="Width" V="3" F="BOUND(4IN,0,FALSE,0 IN,3 IN)"', 'V="1.5" F="Width*0.5"'] },
	],
	[
		'a size redirected to a named cell',
		{ cells: { Width: 'SETATREF(User.W)' }, rows: users(user('W', 2)) },
		{ saved: ['N="Width" V="4" F="SETATREF(User.W)"', 'V="4" U="IN"'] },
	],
	[
		'a reader in a cycle',
		{
			shapes: other(users(user('A', 2, 'User.B+Sheet.1!Width'), user('B', 0, 'User.A-2 IN'))),
		},
		{ refused: 'EDIT_FORMULA_CYCLE' },
	],
	[
		'a reader in an error',
		{
			shapes: other(users('<Row N="E"><Cell N="Value" V="0" E="#REF!" F="Sheet.1!Width"/></Row>')),
		},
		{ refused: 'EDIT_FORMULA_ERROR' },
	],
];

describe('a resize by a handle and a resize by size', () => {
	it.each(table)('agree on %s', async (_, item, outcome) => {
		const bySize = await resize(item);
		const byHandle = await resize(item, { x: 0.5, y: 0.5 });
		expect(byHandle).toEqual(bySize);
		if ('refused' in outcome) return expect(byHandle).toEqual(outcome);
		expect(byHandle.notices).toEqual(outcome.notices ?? []);
		for (const text of outcome.saved) expect(byHandle.parts!.join('\n')).toContain(text);
	});
	it.each([
		['a guarded pin whose value cannot be proven', 'GUARD(DEPENDSON(User.Z)+Width*1.5)'],
		['a guarded pin from a lookup', 'GUARD(CONTAINERSHEETREF(1)!Width*1+1 IN)'],
	])('refuses %s when the left edge is held', async (_, formula) => {
		const item: Drawing = {
			cells: { PinX: formula, LocPinX: '' },
			values: { LocPinX: 0 },
			rows: users(user('Z', 0)),
		};
		expect(await resize(item, { x: 0, y: 0.5 })).toEqual({
			refused: 'EDIT_UNSUPPORTED_DEPENDENCY',
		});
	});
	it('keeps a guarded pin that counts containers and names no cell', async () => {
		const formula = 'GUARD(IF(CONTAINERCOUNT()&gt;9,1,3))';
		const item: Drawing = { cells: { PinX: formula, LocPinX: '' }, values: { LocPinX: 0 } };
		const saved = await resize(item, { x: 0, y: 0.5 });
		expect(saved.parts![0]).toContain(`N="PinX" V="3" F="${formula}"`);
	});
	it('differ only where the handle resize holds its point: a followed pin and a shown field', async () => {
		const anchor: Anchor = { x: 0.5, y: 0.5 };
		// The handle writes the pin it holds, as Visio does; the size alone does not write one.
		const pin: Drawing = { cells: { PinX: 'Width*1.5' } };
		expect((await resize(pin, anchor)).parts![0]).toContain('N="PinX" V="3"/>');
		expect(await resize(pin)).toEqual({ refused: 'EDIT_UNSUPPORTED_DEPENDENCY' });
		const field = (formula: string): Drawing => ({
			rows: `<Text><fld IX="0">2</fld></Text>${section('Field', `<Row IX="0">${cell('Value', 2, formula)}</Row>`)}`,
		});
		for (const formula of ['Width/1 IN', 'INDIRECT(&quot;Wid&quot;&amp;&quot;th&quot;)/1 IN'])
			expect(await resize(field(formula), anchor)).toEqual({
				refused: 'UNSUPPORTED_GEOMETRY_EDIT',
			});
		// The text shown is still right.
		expect((await resize(field('IF(Width&gt;9 IN,1,2)'), anchor)).parts![0]).toContain('V="2"');
	});
});
