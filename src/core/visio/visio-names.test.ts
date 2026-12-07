import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { loadCffMasters } from './cff-masters';
import { editVsdx, type VisioEdit } from './edit';
import { assertEditableFormattingCell } from './edit-formatting-cell-admission';
import { openEditablePackage } from './edit-package';
import { DEFAULTS } from './package-common';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';
import { generatedTheme, themeFixture } from './theme-fixtures';

// Names read from a Visio file must not match Object.prototype members.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

/** The CFF master set of a package whose one master (ID 7) is named `name`. */
async function cff(name: string) {
	const bytes = await fixture({
		masters: [{ id: '7', shapes: shape('8'), attributes: `NameU="${name}"` }],
	});
	return loadCffMasters((await openEditablePackage(bytes, DEFAULTS, () => undefined)).pkg);
}

describe('CFF master names (cff-masters.ts)', () => {
	it.each(NAMES)('a master named %s is not a CFF master', async (name) => {
		const unknown = await cff('notAName');
		expect(unknown.empty).toBe(true);
		const set = await cff(name);
		expect(set.empty).toBe(true);
		expect(set.roleOf('7')).toBeUndefined();
	});
});

describe('formatting cell names (edit-formatting-cell-admission.ts)', () => {
	const code = (name: string) => {
		const node = parseXml(`<Cell N="${name}" V="2" F="Width*2"/>`).documentElement!;
		try {
			assertEditableFormattingCell(node);
			return 'accepted';
		} catch (error) {
			return error instanceof Error && 'code' in error ? String(error.code) : String(error);
		}
	};
	it.each(NAMES)('a cell named %s gets the controlled refusal of an unknown name', (name) => {
		expect(code('notAName')).toBe('EDIT_PROTECTED_CELL');
		expect(code(name)).toBe('EDIT_PROTECTED_CELL');
	});
});

describe('master reference names (edit-master-scope.ts)', () => {
	const locks = ['LockMoveX', 'LockMoveY', 'LockWidth', 'LockHeight', 'LockAspect', 'LockDelete'];
	const dimensions = (inherited: boolean) =>
		cell('PinX', 2) +
		cell('PinY', 3) +
		cell('Width', 3) +
		cell('Height', 3) +
		cell('LocPinX', 1.5, inherited ? 'Inh' : 'Width*0.5') +
		cell('LocPinY', 1.5, inherited ? 'Inh' : 'Height*0.5') +
		cell('Angle', 0);
	const source = (name: string) =>
		fixture({
			document: `<StyleSheets><StyleSheet ID="0">${locks.map((lock) => cell(lock, 0)).join('')}</StyleSheet></StyleSheets>`,
			masters: [
				{
					id: '7',
					shapes: shape(
						'8',
						dimensions(false) + cell('Probe', 3, `Width*${name}`) + rectangle,
						'Type="Shape"',
					),
				},
			],
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', dimensions(true) + rectangle, 'Type="Shape" Master="7"')}</Shapes>`,
				},
			],
		});
	const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 5, y: 6 };
	const outcome = async (name: string) => {
		try {
			await editVsdx(await source(name), [move]);
			return 'accepted';
		} catch (error) {
			return error instanceof Error && 'code' in error ? String(error.code) : String(error);
		}
	};
	it.each(NAMES)('a master formula naming %s is refused like an unknown name', async (name) => {
		// The proof refuses an unknown name with a controlled error; the edit then takes the
		// instance path, so an unknown name ends 'accepted'. A TypeError would escape instead.
		const unknown = await outcome('notAName');
		expect(unknown).toBe('accepted');
		expect(await outcome(name)).toBe(unknown);
	});
});

describe('theme line end names (theme-line.ts)', () => {
	const read = async (type: string, w: string) => {
		const theme = generatedTheme().replaceAll(
			'<a:ln>',
			`<a:ln><a:headEnd type="${type}" w="${w}"/>`,
		);
		const document = await parseVsdx(
			await themeFixture({ theme, contents: cell('BeginArrow', 'Themed') }),
		);
		return document.pages[0]!.shapes[0]!.style;
	};
	it('reads a known end', async () => {
		const style = await read('triangle', 'lg');
		expect([style.startArrow, style.startArrowSize]).toEqual([4, 3]);
	});
	it.each(NAMES)('an end type %s is read like an unknown type', async (name) => {
		const unknown = await read('notAName', 'med');
		const style = await read(name, 'med');
		expect(typeof style.startArrow).toBe('number');
		expect(style.startArrow).toBe(unknown.startArrow);
	});
	it.each(NAMES)('an end width %s is read like an unknown width', async (name) => {
		const unknown = await read('triangle', 'notAName');
		expect(unknown.startArrowSize).toBe(2);
		const style = await read('triangle', name);
		expect(style.startArrowSize).toBe(2);
		expect(style.startArrow).toBe(4);
	});
});
