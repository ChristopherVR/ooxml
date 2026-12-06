// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { history } from 'prosemirror-history';
import { EditorState, NodeSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { loadDocx } from 'ooxml-core/docx';
import { docToModel, modelToDoc } from './model-adapter';
import { shapeNodeView } from './shape-node-view';
import { groupMemberPlugin, selectedGroupMember } from './group-member-plugin';
import { selectedShape, setShapeFill, setShapeText } from './shape-commands';
import { runArrange } from './arrange-controller';
import type { EditorCore } from './editor-core';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
	'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" ' +
	'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const emu = (px: number) => Math.round(px * 9525);

function member(id: number, [x, y, w, h]: number[], fill: string): string {
	return (
		`<wps:wsp><wps:cNvPr id="${id}" name="Shape ${id}"/><wps:cNvSpPr/><wps:spPr>` +
		`<a:xfrm><a:off x="${emu(x!)}" y="${emu(y!)}"/><a:ext cx="${emu(w!)}" cy="${emu(h!)}"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` +
		`</wps:spPr><wps:bodyPr/></wps:wsp>`
	);
}

/** A package with one inline group, 240 x 120 px: a red square on the left, a blue one right. */
async function groupPackage(): Promise<Uint8Array> {
	const group =
		`<w:r><w:drawing><wp:inline><wp:extent cx="${emu(240)}" cy="${emu(120)}"/><wp:docPr id="1" name="Group 1"/>` +
		`<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">` +
		`<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(240)}" cy="${emu(120)}"/>` +
		`<a:chOff x="0" y="0"/><a:chExt cx="${emu(240)}" cy="${emu(120)}"/></a:xfrm></wpg:grpSpPr>` +
		member(2, [0, 0, 100, 100], 'FF0000') +
		member(3, [140, 20, 100, 100], '0000FF') +
		`</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${NS}><w:body><w:p>${group}</w:p></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

async function editor() {
	const loaded = await loadDocx(await groupPackage());
	const doc = modelToDoc(loaded.model);
	let pos = -1;
	doc.descendants((node, at) => {
		if (node.attrs.shape) pos = at;
		return pos < 0;
	});
	const host = document.createElement('div');
	document.body.append(host);
	const view = new EditorView(host, {
		state: EditorState.create({
			doc,
			selection: NodeSelection.create(doc, pos),
			plugins: [history(), groupMemberPlugin()],
		}),
		nodeViews: {
			image: (node, nodeView, getPos, decorations) =>
				shapeNodeView(
					node,
					nodeView,
					getPos as () => number,
					() => undefined,
					undefined,
					undefined,
					decorations,
				),
		},
	});
	const drawing = host.querySelector<HTMLElement>('.dve-shape')!;
	const click = (x: number, y: number) =>
		drawing.dispatchEvent(
			new MouseEvent('pointerdown', { bubbles: true, cancelable: true, clientX: x, clientY: y }),
		);
	const save = async () => {
		const bytes = await loaded.save(docToModel(view.state.doc, loaded.model));
		return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	};
	return { view, pos, host, click, save };
}

const members = (xml: string) => [...xml.matchAll(/<wps:wsp>[^]*?<\/wps:wsp>/g)].map((m) => m[0]);
const key = (view: EditorView, name: string) =>
	view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true }));

describe('selecting one member of a drawing group', () => {
	it('selects the member under a click inside the selected group and frames it', async () => {
		const { view, host, click } = await editor();
		click(190, 70);
		expect(selectedGroupMember(view.state)?.index).toBe(1);
		const frame = host.querySelector<HTMLElement>('.dve-group-member')!;
		expect(frame.hidden).toBe(false);
		expect([frame.style.left, frame.style.top, frame.style.width]).toEqual([
			'140px',
			'20px',
			'100px',
		]);
		// A click between the members keeps the group selected, without a member.
		click(120, 110);
		expect(selectedGroupMember(view.state)).toBeUndefined();
		expect(view.state.selection).toBeInstanceOf(NodeSelection);
		click(10, 10);
		expect(selectedShape(view.state)?.member?.index).toBe(0);
		key(view, 'Escape');
		expect(selectedGroupMember(view.state)).toBeUndefined();
		expect(frame.hidden).toBe(true);
	});

	it('changes only the selected member and saves only its XML', async () => {
		const { view, click, save } = await editor();
		const original = members(await save());
		click(10, 10);
		expect(setShapeFill(view, '#00ff00')).toBe(true);
		expect(setShapeText(view, ['Hi'])).toBe(true);
		key(view, 'ArrowRight');
		runArrange({ pages: { viewMode: 'web' }, readOnly: false } as unknown as EditorCore, view, {
			key: 'rotate',
			value: 'right',
		});
		// Still the same member after each change.
		expect(selectedGroupMember(view.state)?.index).toBe(0);
		const saved = members(await save());
		expect(saved[1]).toBe(original[1]);
		expect(saved[0]).toContain('<a:srgbClr val="00FF00"/>');
		expect(saved[0]).toContain('<w:t>Hi</w:t>');
		expect(saved[0]).toContain('<a:xfrm rot="5400000"><a:off x="95250" y="0"/>');
	});

	it('deletes the selected member, and the last one deletes the group', async () => {
		const { view, click, save } = await editor();
		click(10, 10);
		key(view, 'Delete');
		expect(selectedGroupMember(view.state)).toBeUndefined();
		const saved = members(await save());
		expect(saved).toHaveLength(1);
		expect(saved[0]).toContain('0000FF');
		click(190, 70);
		key(view, 'Delete');
		expect(members(await save())).toHaveLength(0);
	});
});
