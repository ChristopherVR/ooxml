// @vitest-environment jsdom
// The drawings of a shared document whose shape, text box or picture holds what no editor writes: the page
// that is edited draws the attributes themselves, and every other view and the file the model.
import { createDocument, type Paragraph } from 'ooxml-core/docx';
import { shapePaint } from 'ooxml-core/docx/layout';
import { paragraphAnchors } from 'ooxml-core/docx/ui';
import { EditorState, NodeSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { runArrange } from './arrange-controller';
import type { EditorCore } from './editor-core';
import { checkSharedBodies, docToModel } from './model-adapter';
import { picturesOutsideText } from './picture-compress-stories';
import { pictureOf } from './picture-format-commands';
import { paintPicture } from './picture-paint';
import { shapeSpecOf } from './print-float-locate';
import { schema } from './schema';
import { selectedShape } from './shape-commands';
import * as sharedBody from './shared-body';
import * as sharedSettings from './shared-settings';
import { bookmarkStories } from './story-bookmarks';
import { paintShape } from './story-render';
import { selectedTextBox, textBoxDrawingAttrs } from './text-box-commands';
import { editableTextBox } from './text-box-story';
import { textBoxStoryAttrs } from './text-box-story-open';

beforeAll(() => checkSharedBodies(sharedBody, sharedSettings));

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

describe("a co-author's picture", () => {
	const picture = (more: Record<string, unknown>) =>
		schema.node('image', {
			partName: 'word/media/image1.png',
			contentType: 'image/png',
			widthPx: 100,
			heightPx: 50,
			...Object.fromEntries(
				Object.entries(more).map(([name, value]) => [name, JSON.stringify(value)]),
			),
		});
	const shown = (node: Drawing): string => {
		const holder = document.createElement('span');
		const content = holder.appendChild(document.createElement('img'));
		paintPicture(content, node, () => 'blob:picture');
		return holder.innerHTML;
	};

	it.each<[string, Record<string, unknown>]>([
		['effects that are no list', { effects: {} }],
		['a border without a colour', { outline: { fill: { kind: 'solid' }, dash: odd } }],
		['a shape without a name', { geometry: { preset: odd } }],
		['a crop that is none', { pictureFill: { crop: { cropLeft: odd }, layout: { tile: 5 } } }],
		['colour effects that are none', { pictureFill: { effects: [null, { kind: 'alphaModFix' }] } }],
		['a turn that is no number', { transform: { rotation: odd } }],
		['a camera that is none', { picture3d: 5 }],
	])('is drawn without %s, on the page and from the model', (_name, wrong) => {
		const node = picture(wrong);
		expect(shown(node)).toContain('blob:picture');
		expect(shown(node)).not.toMatch(/NaN|undefined|\[object/);
		expect(modelled(node)?.partName).toBe('word/media/image1.png');
	});

	it('is changed by a command without what is wrong in it', () => {
		const crop = { cropLeft: 0.25 };
		const node = picture({ effects: {}, pictureFill: { kind: 'picture', crop, effects: [null] } });
		expect(pictureOf(node)).toMatchObject({ pictureFill: { kind: 'picture', crop, effects: [] } });
		expect(pictureOf(node)).not.toHaveProperty('effects');
	});
});

describe("a command on a co-author's text box", () => {
	const kept = { type: 'paragraph', id: 'b', runs: [{ text: 'kept' }] };
	const views: EditorView[] = [];
	afterEach(() => views.splice(0).forEach((view) => view.destroy()));
	/** An editor with `node` selected, as far as these commands use one. */
	function open(node: Drawing) {
		const doc = schema.node('doc', null, [schema.node('paragraph', { id: 'p' }, [node])]);
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({ doc, selection: NodeSelection.create(doc, 1) }),
			handleScrollToSelection: () => true,
		});
		views.push(view);
		const core = {
			view,
			model: createDocument(),
			readOnly: false,
			pages: { viewMode: 'web' },
			parts: { activeView: () => undefined, activeStoryKey: () => undefined },
			targetView: () => view,
		} as unknown as EditorCore;
		return { core, view, content: () => view.state.doc.nodeAt(1)!.attrs.textBoxContent };
	}

	it('turns its text without what is wrong in it, and does nothing without any blocks', () => {
		const action = { key: 'direction', value: 'clockwise' };
		const box = open(drawing({ preset: 'rect' }, { blocks: [null, kept], insetTopEmu: odd }));
		runArrange(box.core, box.view, action);
		expect(JSON.parse(box.content())).toEqual({ blocks: [kept], vertical: 'vert' });
		const none = open(drawing({ preset: 'rect' }, { blocks: 5 }));
		runArrange(none.core, none.view, action);
		expect(none.content()).toBe('{"blocks":5}');
	});

	it('lists and deletes its bookmarks where its blocks are', () => {
		const runs = [{ text: 'A marked word' }];
		const anchors = paragraphAnchors(runs, [
			{ name: 'marked', edge: 'start', offset: 2 },
			{ name: 'marked', edge: 'end', offset: 8 },
		]);
		const marked = { ...kept, runs, bookmarks: ['marked'], bookmarkAnchors: anchors };
		const { core, content } = open(drawing({ preset: 'rect' }, { blocks: [null, marked] }));
		const stories = bookmarkStories(core);
		expect(stories.list()).toEqual(['marked']);
		expect(stories.remove('marked')).toBe(true);
		expect(stories.list()).toEqual([]);
		expect(JSON.parse(content()).blocks).toHaveLength(1);
		const none = open(drawing({ preset: 'rect' }, { blocks: { bookmark: 1 } }));
		expect(bookmarkStories(none.core).list()).toEqual([]);
	});

	it('finds its pictures, and stores its blocks, without what is wrong in it', () => {
		const image = { relId: 'r', partName: 'word/media/a.png', contentType: 'image/png' };
		const run = { text: '', image: { ...image, widthPx: 5, heightPx: 5 } };
		const blocks = [null, { ...kept, runs: [run] }];
		const node = drawing({ preset: 'rect' }, { blocks, insetTopEmu: odd });
		const none = drawing({ preset: 'rect' }, { blocks: 5 });
		const doc = schema.node('doc', null, [schema.node('paragraph', { id: 'p' }, [node, none])]);
		expect(picturesOutsideText(doc, createDocument())).toEqual([run.image]);
		expect(JSON.parse(textBoxStoryAttrs(node, []).textBoxContent)).toEqual({ blocks: [] });
		expect(JSON.parse(textBoxStoryAttrs(none, []).textBoxContent)).toEqual({ blocks: [] });
	});
});
