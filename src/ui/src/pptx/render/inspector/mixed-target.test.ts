import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { inspectorFieldPatch, resolveInspectorSections } from './inspector-field-model';
import {
	otherTargetsOf,
	selectionTarget,
	shapeStyleTarget,
	withOtherTargets,
} from './mixed-target';
import { SHAPE_LINE_SECTIONS } from './shape-line-fields';

const shape = (id: string, shapeStyle: ShapeStyle) =>
	({ id, type: 'shape', x: 0, y: 0, width: 1, height: 1, shapeStyle }) as PptxElement;
const field = (target: ShapeStyle | undefined, id: string) =>
	resolveInspectorSections(SHAPE_LINE_SECTIONS, target)[0]!.fields.find((one) => one.id === id)!;

describe('fields over a selection that disagrees', () => {
	const first: ShapeStyle = { strokeWidth: 2, strokeDash: 'dash', strokeOpacity: 0.5 };
	const picture = { id: 'p', type: 'picture', x: 0, y: 0, width: 1, height: 1 } as PptxElement;
	const selection = [
		shape('a', first),
		shape('b', { strokeWidth: 5, strokeDash: 'dash', strokeOpacity: 1 }),
		{ ...picture, type: 'table' } as PptxElement,
	];
	const target = selectionTarget<ShapeStyle | undefined>(first, selection, shapeStyleTarget);

	it('leaves number boxes and drop-downs empty, and shows what all share', () => {
		expect(field(target, 'strokeWidth')).toMatchObject({ value: '', mixed: true });
		expect(field(target, 'strokeDash')).toMatchObject({ value: 'dash', mixed: false });
		expect(field(first, 'strokeWidth')).toMatchObject({ value: 2, mixed: false });
		// A slider has no empty state.
		expect(field(target, 'strokeOpacity')).toMatchObject({ value: 50, mixed: true });
	});

	it('changes nothing when a field is left empty, and the rest when one is set', () => {
		const patch = (value: string) =>
			inspectorFieldPatch(SHAPE_LINE_SECTIONS, 'line', 'strokeWidth', target, value);
		expect(patch('')).toBeUndefined();
		expect(patch('3')).toEqual({ strokeWidth: 3 });
	});

	it('compares defaults with the values they stand for', () => {
		const plain = withOtherTargets<ShapeStyle>({}, [{ lineCap: 'flat' }]);
		expect(field(plain, 'lineCap')).toMatchObject({ value: 'flat', mixed: false });
	});

	it('does not carry the others into a copy, so none of them reaches the document', () => {
		expect(otherTargetsOf(target)).toHaveLength(1);
		expect(otherTargetsOf({ ...target })).toEqual([]);
		expect(
			selectionTarget<ShapeStyle | undefined>(first, selection.slice(0, 1), shapeStyleTarget),
		).toBe(first);
		expect(selectionTarget<ShapeStyle | undefined>(first, selection, undefined)).toBe(first);
	});
});
