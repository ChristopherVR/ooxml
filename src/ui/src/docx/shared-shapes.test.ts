// @vitest-environment jsdom
// The drawings of a shared document whose shape or text box holds what no editor writes: the page
// that is edited draws the attributes themselves, and every other view and the file the model.
import { createDocument, type Paragraph } from 'ooxml-core/docx';
import { shapePaint } from 'ooxml-core/docx/layout';
import { EditorState, NodeSelection } from 'prosemirror-state';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkSharedBodies, docToModel } from './model-adapter';
import { shapeSpecOf } from './print-float-locate';
import { schema } from './schema';
import { selectedShape } from './shape-commands';
import * as sharedBody from './shared-body';
import { paintShape } from './story-render';
import { selectedTextBox, textBoxDrawingAttrs } from './text-box-commands';
import { editableTextBox } from './text-box-story';

beforeAll(() => checkSharedBodies(sharedBody));

const odd = { toString: 1, valueOf: 1 };
const drawing = (shape: unknown, textBoxContent?: unknown, more: object = {}) =>
	schema.node('image', {
		relId: '',
		partName: '',
		contentType: '',
		widthPx: 100,
		heightPx: 50,
		unsupported: 'Shape',
		shape: typeof shape === 'string' ? shape : JSON.stringify(shape),
		...(textBoxContent !== undefined && { textBoxContent: JSON.stringify(textBoxContent) }),
		...more,
	});
type Drawing = ReturnType<typeof drawing>;

function painted(node: Drawing): HTMLElement {
	const holder = document.createElement('span');
	paintShape(document.createElement('span'), holder, node, undefined, undefined);
	return holder;
}
/** The drawing in the model that is saved, printed and laid out. */
function modelled(node: Drawing) {
	const doc = schema.node('doc', null, [schema.node('paragraph', { id: 'p' }, [node])]);
	const { blocks } = docToModel(doc, createDocument(), undefined, true);
	return (blocks[0] as Paragraph).runs[0]?.image;
}

describe("a co-author's drawing", () => {
	it.each<[string, object]>([
		['legacy WordArt without lines', { textPath: {} }],
		['a fill without a colour', { fill: { kind: 'solid' } }],
		['geometry that does not parse', { customGeometryXml: '<a' }],
		['effects that are no list', { effects: {} }],
		['a member that is nothing', { groupChildren: [null] }],
		['a turn that is no number', { rotation: odd }],
	])('is drawn without %s, on the page and from the model', (_name, wrong) => {
		const node = drawing({ preset: 'rect', ...wrong });
		expect(painted(node).querySelector('svg')).not.toBeNull();
		const image = modelled(node)!;
		expect(image.shape?.preset).toBe('rect');
		expect(shapePaint(image).chart?.svg).toContain('<svg');
	});

	it('is a frame with its name when it has no shape, and is not in the file', () => {
		for (const shape of ['{', '[]', '{}', '{"preset":5}'])
			expect(painted(drawing(shape)).textContent).toBe('Shape');
		expect(modelled(drawing({ preset: 5 }))).toBeUndefined();
	});

	it('is drawn without a text box that holds no blocks, or without its wrong blocks', () => {
		const kept = { type: 'paragraph', id: 'b', runs: [{ text: 'kept' }] };
		for (const content of [{}, { blocks: 5 }]) {
			const node = drawing({ preset: 'rect' }, content);
			expect(painted(node).querySelector('svg')).not.toBeNull();
			expect(modelled(node)).not.toHaveProperty('textBoxContent');
			expect(editableTextBox(node)).toBeUndefined();
		}
		const node = drawing({ preset: 'rect' }, { blocks: [null, { type: 'paragraph' }, kept] });
		expect(painted(node).querySelector('.dve-text-box-content')?.textContent).toBe('kept');
		expect(modelled(node)?.textBoxContent?.blocks).toEqual([kept]);
	});

	it('can be selected and changed', () => {
		const node = drawing({ preset: 'rect', fill: { kind: 'solid' }, editable: true }, {});
		const doc = schema.node('doc', null, [schema.node('paragraph', { id: 'p' }, [node])]);
		const state = EditorState.create({ doc, selection: NodeSelection.create(doc, 1) });
		const spec = { preset: 'rect', editable: true };
		expect(selectedShape(state)?.spec).toEqual(spec);
		expect(shapeSpecOf(node)).toEqual(spec);
		expect(selectedTextBox(state)).toBeNull();
		const attrs = textBoxDrawingAttrs(['new'], true, node.attrs);
		expect(attrs.textBoxContent).toContain('"new"');
	});
});
