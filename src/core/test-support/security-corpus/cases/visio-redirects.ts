// A formula passes a new value on with SETATREF. Several calls in each cell of a chain name the next
// one, so that following each call by itself multiplies with every step of the chain.
import { editVsdx, VisioPackageError } from '../../../visio';
import { cell, fixture, rectangle, section, shape } from '../../../visio/test-fixtures';
import type { SecurityCase } from '../case';

const CALLS = 16;
const STEPS = 7;
/** PinX and a chain of User cells, each the largest of what `call` passes on to the next. */
async function drawing(
	call: (next: string, index: number) => string,
	last = '',
): Promise<Uint8Array> {
	const formula = (step: number) =>
		`MAX(${Array.from({ length: CALLS }, (_, index) => call(`User.C${step}`, index)).join(',')})`;
	const inches = (name: string, value: number, source: string) =>
		cell(name, value, source).replace('/>', ' U="IN"/>');
	const rows = Array.from(
		{ length: STEPS },
		(_, step) =>
			`<Row N="C${step}">${inches('Value', 2, step + 1 < STEPS ? formula(step + 1) : last)}</Row>`,
	);
	const body = `${inches('PinX', 2, formula(0))}${cell('PinY', 2)}${cell('Width', 1)}${cell('Height', 1)}`;
	return fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', `${body}${rectangle}${section('User', rows.join(''))}`)}</Shapes>`,
			},
		],
	});
}
const move = async (bytes: Uint8Array) => {
	try {
		const { bytes: moved } = await editVsdx(bytes, [
			{ type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 2 },
		]);
		return moved.length > 0 ? 'moved' : 'empty';
	} catch (error) {
		if (error instanceof VisioPackageError) return error.code;
		throw error;
	}
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'a value passed on by several calls at every step of a chain is worked out once per cell',
		limits: { ms: 3000, heapMb: 256 },
		run: async () => move(await drawing((next) => `SETATREF(${next})`)),
		expected: 'moved',
	},
	{
		name: 'a chain that passes on another value with every call is refused after a few cells',
		limits: { ms: 3000, heapMb: 256 },
		run: async () =>
			move(
				await drawing(
					(next, index) => `SETATREF(${next},SETATREFEVAL(SETATREFEXPR(1 in)*1.0${index + 10}))`,
					// Whatever it is given, the last cell holds one inch: no two calls contradict each other.
					'BOUND(1 in,0,FALSE,1 in,1 in)',
				),
			),
		expected: 'EDIT_PROTECTED_CELL',
	},
];
