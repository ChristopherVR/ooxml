import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	deleteGroupMember,
	editGroupMember,
	groupMemberAt,
	groupMemberBox,
	loadDocx,
	type Paragraph,
} from './index';
import {
	groupDrawing,
	groupShapeXml,
	inlineGraphic,
	picturePackage,
} from './test-support/picture-package';

const CANVAS_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';

const size = { widthPx: 240, heightPx: 120 };

async function opened() {
	const loaded = await loadDocx(await picturePackage(`<w:p>${groupDrawing()}</w:p>`));
	const run = (loaded.model.blocks[0] as Paragraph).runs.find((item) => item.image)!;
	return { loaded, run };
}

async function savedXml(loaded: Awaited<ReturnType<typeof loadDocx>>) {
	const bytes = await loaded.save(loaded.model);
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return { xml, bytes };
}

/**
 * The group's member elements as saved, in order, with empty elements written short (a saved
 * document part is serialized that way throughout; the fixture writes some long).
 */
const members = (xml: string) =>
	[...xml.matchAll(/<(wps:wsp|pic:pic)>[^]*?<\/\1>/g)].map((match) =>
		match[0].replace(/<([\w:]+)([^<>]*)><\/\1>/g, '<$1$2/>'),
	);

describe('editing one member of a drawing group', () => {
	it('finds the member under a point and its box, in the group as drawn', async () => {
		const { run } = await opened();
		const shape = run.image!.shape!;
		expect(groupMemberAt(shape, { x: 50, y: 50 }, size)).toBe(0);
		expect(groupMemberAt(shape, { x: 170, y: 30 }, size)).toBe(1);
		expect(groupMemberAt(shape, { x: 170, y: 90 }, size)).toBe(2);
		expect(groupMemberAt(shape, { x: 110, y: 110 }, size)).toBeUndefined();
		// Drawn at twice the size, the boxes double.
		expect(groupMemberBox(shape, 1, { widthPx: 480, heightPx: 240 })).toEqual({
			x: 240,
			y: 20,
			width: 200,
			height: 100,
		});
	});

	it('patches only the edited members and keeps the others byte for byte', async () => {
		const { loaded, run } = await opened();
		const original = members((await savedXml(loaded)).xml);
		let shape = editGroupMember(run.image!.shape!, size, 0, {
			box: { x: 10, y: 20, width: 80, height: 60 },
			fill: { kind: 'solid', color: { kind: 'srgb', value: '00FF00', transforms: [] } },
		});
		shape = editGroupMember(shape, size, 1, { transform: { rotation: 30, flipH: true } });
		shape = deleteGroupMember(shape, 2)!;
		run.image = { ...run.image!, shape };
		const { xml, bytes } = await savedXml(loaded);
		const saved = members(xml);
		expect(saved).toHaveLength(2);
		expect(saved[0]).toContain('<a:off x="95250" y="190500"/><a:ext cx="762000" cy="571500"/>');
		expect(saved[0]).toContain('<a:srgbClr val="00FF00"/>');
		expect(saved[0]).not.toContain('FF0000');
		// Only the picture's rotation changed.
		expect(saved[1]).toBe(original[1]!.replace('<a:xfrm>', '<a:xfrm rot="1800000" flipH="1">'));
		const reopened = await loadDocx(bytes);
		const group = (reopened.model.blocks[0] as Paragraph).runs.find((item) => item.image)!.image!
			.shape!;
		expect(group.groupChildren).toHaveLength(2);
		expect(group.groupChildren![1]!.picture?.transform).toMatchObject({
			rotation: 30,
			flipH: true,
		});
	});

	it('changes a member text and outline, and keeps the rest of the group', async () => {
		const { loaded, run } = await opened();
		const original = members((await savedXml(loaded)).xml);
		run.image = {
			...run.image!,
			shape: editGroupMember(run.image!.shape!, size, 2, {
				text: ['Changed'],
				line: { fill: { kind: 'solid', color: { kind: 'srgb', value: '000000', transforms: [] } } },
			}),
		};
		const saved = members((await savedXml(loaded)).xml);
		expect(saved[0]).toBe(original[0]);
		expect(saved[1]).toBe(original[1]);
		expect(saved[2]).toContain('<w:t>Changed</w:t>');
		expect(saved[2]).not.toContain('Hello');
		expect(saved[2]).toMatch(/<a:ln>.*<a:srgbClr val="000000"\/>.*<\/a:ln>/);
	});

	it('moves a member of a drawing canvas and keeps the canvas background', async () => {
		const canvas = inlineGraphic(
			CANVAS_URI,
			'<wpc:wpc><wpc:bg><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wpc:bg><wpc:whole/>' +
				groupShapeXml(2, 'rect', [10, 10, 50, 50], 'FF0000') +
				'</wpc:wpc>',
			240 * 9525,
			120 * 9525,
		);
		const loaded = await loadDocx(await picturePackage(`<w:p>${canvas}</w:p>`));
		const run = (loaded.model.blocks[0] as Paragraph).runs.find((item) => item.image)!;
		const shape = run.image!.shape!;
		// The canvas background is drawn as its first child, which is not a member.
		const index = groupMemberAt(shape, { x: 30, y: 30 }, size)!;
		expect(shape.groupChildren![index]!.sourceIndex).toBe(2);
		run.image = {
			...run.image!,
			shape: editGroupMember(shape, size, index, { box: { x: 100, y: 40, width: 50, height: 50 } }),
		};
		const { xml } = await savedXml(loaded);
		expect(xml).toContain(
			'<wpc:bg><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wpc:bg><wpc:whole/>',
		);
		expect(xml).toContain('<a:off x="952500" y="381000"/><a:ext cx="476250" cy="476250"/>');
	});
});
