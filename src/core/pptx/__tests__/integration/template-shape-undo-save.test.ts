/**
 * Regression guard for L2095: saving copies and undone edits of layout and
 * master shapes (shapes, groups, and mc:AlternateContent-wrapped shapes).
 *
 * A save writes model fields into an element's `rawXml`, which is shared by
 * every undo snapshot and every copy of that element. Layout and master shapes
 * other than tables used to be mutated in place, so undoing after a save could
 * not restore unmodelled XML (such as scheme colour transforms or group locks),
 * and copying a template shape risked mutating the original's markup.
 */
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { duplicateElement, PptxHandler } from '../../index';
import type { GroupPptxElement, PptxElement, PptxSlide } from '../../index';

const LAYOUT_PATH = 'ppt/slideLayouts/slideLayout7.xml';
const MASTER_PATH = 'ppt/slideMasters/slideMaster1.xml';

const SCHEME_FILL =
	'<a:solidFill><a:schemeClr val="accent6"><a:lumMod val="20000"/><a:lumOff val="80000"/>' +
	'</a:schemeClr></a:solidFill>';

const handlers: PptxHandler[] = [];
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
});

function asArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

function decorativeShapeXml(
	id: number,
	name: string,
	xEmu: number,
	yEmu: number,
	text: string,
): string {
	return (
		`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/>` +
		`<p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
		`<p:spPr><a:xfrm><a:off x="${xEmu}" y="${yEmu}"/><a:ext cx="1828800" cy="457200"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${SCHEME_FILL}</p:spPr>` +
		`<p:txBody><a:bodyPr/><a:lstStyle/>` +
		`<a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>` +
		`</p:txBody></p:sp>`
	);
}

function layoutGroupXml(): string {
	const box = (id: number, name: string, x: number) =>
		`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
		`<p:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>` +
		`<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${SCHEME_FILL}</p:spPr>` +
		`<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;
	return (
		`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="200" name="LayoutGroup"/>` +
		`<p:cNvGrpSpPr><a:grpSpLocks noUngrp="1" noMove="1"/></p:cNvGrpSpPr><p:nvPr/></p:nvGrpSpPr>` +
		`<p:grpSpPr><a:xfrm><a:off x="457200" y="5029200"/><a:ext cx="914400" cy="457200"/>` +
		`<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="457200"/></a:xfrm></p:grpSpPr>` +
		`${box(201, 'GroupBox1', 0)}</p:grpSp>`
	);
}

function alternateContentShapeXml(): string {
	return (
		`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">` +
		`<mc:Choice Requires="a14">${decorativeShapeXml(210, 'AcLayoutShape', 150000, 250000, 'AC-ORIG')}</mc:Choice>` +
		`<mc:Fallback>${decorativeShapeXml(210, 'AcLayoutShapeFallback', 150000, 250000, 'AC-FALLBACK')}</mc:Fallback>` +
		`</mc:AlternateContent>`
	);
}

async function buildDeckWithTemplateShapes(): Promise<ArrayBuffer> {
	const created = await PresentationBuilder.create({ initialSlideCount: 1 });
	const seed = await created.handler.save(created.data.slides);
	created.handler.dispose();

	const zip = await JSZip.loadAsync(seed);
	const layoutXml = await zip.file(LAYOUT_PATH)!.async('string');
	const masterXml = await zip.file(MASTER_PATH)!.async('string');

	const layoutInjected =
		decorativeShapeXml(90, 'LayoutBadge', 100000, 200000, 'LAYOUT-ORIG') +
		layoutGroupXml() +
		alternateContentShapeXml();
	const masterInjected = decorativeShapeXml(91, 'MasterBadge', 300000, 400000, 'MASTER-ORIG');

	zip.file(LAYOUT_PATH, layoutXml.replace('</p:spTree>', `${layoutInjected}</p:spTree>`));
	zip.file(MASTER_PATH, masterXml.replace('</p:spTree>', `${masterInjected}</p:spTree>`));

	return asArrayBuffer(await zip.generateAsync({ type: 'uint8array' }));
}

async function openDeck() {
	const handler = new PptxHandler();
	handlers.push(handler);
	const data = await handler.load(await buildDeckWithTemplateShapes());
	return { handler, data };
}

async function partXml(bytes: Uint8Array, partPath: string): Promise<string> {
	const zip = await JSZip.loadAsync(bytes);
	return zip.file(partPath)!.async('string');
}

function shapeBlockById(xml: string, id: string): string {
	const marker = `id="${id}"`;
	const at = xml.indexOf(marker);
	expect(at, `shape with ${marker} should exist`).toBeGreaterThan(-1);
	const start = xml.lastIndexOf('<p:sp>', at);
	const end = xml.indexOf('</p:sp>', at);
	return xml.slice(start, end + '</p:sp>'.length);
}

function countById(xml: string, id: string): number {
	return [...xml.matchAll(new RegExp(`<p:cNvPr[^>]*\\bid="${id}"`, 'gu'))].length;
}

describe('undoing edits to inherited layout and master shapes', () => {
	it('restores original markup (including unmodelled scheme fill and name) on layout and master shapes', async () => {
		const { handler, data } = await openDeck();
		const originalSlide = data.slides[0]!;
		const layoutOrig = originalSlide.elements.find((el) => el.name === 'LayoutBadge')!;
		const masterOrig = originalSlide.elements.find((el) => el.name === 'MasterBadge')!;
		const layoutRawBefore = JSON.stringify(layoutOrig.rawXml);
		const masterRawBefore = JSON.stringify(masterOrig.rawXml);

		// Immutable edit (like an editor command): new element objects sharing rawXml.
		const editedSlide: PptxSlide = {
			...originalSlide,
			isDirty: true,
			elements: originalSlide.elements.map((el) => {
				if (el === layoutOrig && 'shapeStyle' in el && 'text' in el) {
					return {
						...el,
						x: el.x + 120,
						name: 'LayoutBadgeRenamed',
						text: 'LAYOUT-EDITED',
						shapeStyle: {
							...el.shapeStyle,
							fillMode: 'solid' as const,
							fillColor: '#FF0000',
							fillColorRef: undefined,
						},
					};
				}
				if (el === masterOrig && 'shapeStyle' in el && 'text' in el) {
					return {
						...el,
						y: el.y + 80,
						name: 'MasterBadgeRenamed',
						text: 'MASTER-EDITED',
						shapeStyle: {
							...el.shapeStyle,
							fillMode: 'solid' as const,
							fillColor: '#00AA00',
							fillColorRef: undefined,
						},
					};
				}
				return el;
			}),
		};

		const editedBytes = await handler.save([editedSlide]);
		const editedLayoutXml = await partXml(editedBytes, LAYOUT_PATH);
		const editedMasterXml = await partXml(editedBytes, MASTER_PATH);

		// Edits persisted to the owning template parts.
		const editedLayoutSp = shapeBlockById(editedLayoutXml, '90');
		expect(editedLayoutSp).toContain('name="LayoutBadgeRenamed"');
		expect(editedLayoutSp).toContain('LAYOUT-EDITED');
		expect(editedLayoutSp).toContain('<a:srgbClr val="FF0000"');
		expect(editedLayoutSp).not.toContain('lumMod');

		const editedMasterSp = shapeBlockById(editedMasterXml, '91');
		expect(editedMasterSp).toContain('name="MasterBadgeRenamed"');
		expect(editedMasterSp).toContain('MASTER-EDITED');
		expect(editedMasterSp).toContain('<a:srgbClr val="00AA00"');
		expect(editedMasterSp).not.toContain('lumMod');

		// Original undo snapshot rawXml was NOT mutated in place.
		expect(JSON.stringify(layoutOrig.rawXml)).toBe(layoutRawBefore);
		expect(JSON.stringify(masterOrig.rawXml)).toBe(masterRawBefore);

		// Undo back to the original slide snapshot and save again.
		const undoneBytes = await handler.save([{ ...originalSlide, isDirty: true }]);
		const undoneLayoutXml = await partXml(undoneBytes, LAYOUT_PATH);
		const undoneMasterXml = await partXml(undoneBytes, MASTER_PATH);

		// No duplicate shapes were created even across a rename undo.
		expect(countById(undoneLayoutXml, '90')).toBe(1);
		expect(countById(undoneMasterXml, '91')).toBe(1);

		// Original name, text, position, and unmodelled schemeClr transforms are restored.
		const undoneLayoutSp = shapeBlockById(undoneLayoutXml, '90');
		expect(undoneLayoutSp).toContain('name="LayoutBadge"');
		expect(undoneLayoutSp).toContain('LAYOUT-ORIG');
		expect(undoneLayoutSp).toContain('x="100000"');
		expect(undoneLayoutSp).toContain('<a:schemeClr val="accent6"');
		expect(undoneLayoutSp).toContain('<a:lumMod val="20000"');
		expect(undoneLayoutSp).toContain('<a:lumOff val="80000"');
		expect(undoneLayoutSp).not.toContain('FF0000');

		const undoneMasterSp = shapeBlockById(undoneMasterXml, '91');
		expect(undoneMasterSp).toContain('name="MasterBadge"');
		expect(undoneMasterSp).toContain('MASTER-ORIG');
		expect(undoneMasterSp).toContain('y="400000"');
		expect(undoneMasterSp).toContain('<a:schemeClr val="accent6"');
		expect(undoneMasterSp).toContain('<a:lumMod val="20000"');
		expect(undoneMasterSp).not.toContain('00AA00');
	});

	it('restores an edited inherited layout group on undo without mutating original rawXml', async () => {
		const { handler, data } = await openDeck();
		const originalSlide = data.slides[0]!;
		const origGroup = originalSlide.elements.find(
			(el): el is GroupPptxElement => el.type === 'group' && el.name === 'LayoutGroup',
		)!;
		const origGroupRawBefore = JSON.stringify(origGroup.rawXml);
		const origChildRawBefore = JSON.stringify(origGroup.children[0]!.rawXml);

		const editedGroup: GroupPptxElement = {
			...origGroup,
			x: origGroup.x + 60,
			locks: { ...origGroup.locks, noMove: false, noSelect: true },
			children: origGroup.children.map((child) =>
				'text' in child ? { ...child, text: 'GROUP-CHILD-EDITED' } : child,
			),
		};
		const editedSlide: PptxSlide = {
			...originalSlide,
			isDirty: true,
			elements: originalSlide.elements.map((el) => (el === origGroup ? editedGroup : el)),
		};

		const editedBytes = await handler.save([editedSlide]);
		const editedXml = await partXml(editedBytes, LAYOUT_PATH);
		expect(editedXml).toContain('GROUP-CHILD-EDITED');
		expect(editedXml).toContain('noSelect="1"');

		// Original group and child rawXml stayed untouched.
		expect(JSON.stringify(origGroup.rawXml)).toBe(origGroupRawBefore);
		expect(JSON.stringify(origGroup.children[0]!.rawXml)).toBe(origChildRawBefore);

		// Undo back to original group and save.
		const undoneBytes = await handler.save([{ ...originalSlide, isDirty: true }]);
		const undoneXml = await partXml(undoneBytes, LAYOUT_PATH);
		expect(countById(undoneXml, '200')).toBe(1);
		expect(undoneXml).toContain('GroupBox1');
		expect(undoneXml).not.toContain('GROUP-CHILD-EDITED');
		expect(undoneXml).toContain('noUngrp="1"');
		expect(undoneXml).toContain('noMove="1"');
		expect(undoneXml).not.toContain('noSelect="1"');
	});

	it('preserves mc:AlternateContent envelope and fallback across edit and undo of a layout shape', async () => {
		const { handler, data } = await openDeck();
		const originalSlide = data.slides[0]!;
		const acOrig = originalSlide.elements.find((el) => el.name === 'AcLayoutShape')!;
		const acRawBefore = JSON.stringify(acOrig.rawXml);

		const editedSlide: PptxSlide = {
			...originalSlide,
			isDirty: true,
			elements: originalSlide.elements.map((el) =>
				el === acOrig && 'text' in el ? { ...el, text: 'AC-EDITED' } : el,
			),
		};

		const editedBytes = await handler.save([editedSlide]);
		const editedXml = await partXml(editedBytes, LAYOUT_PATH);
		expect(editedXml).toContain('AC-EDITED');
		expect(editedXml).toContain('<mc:AlternateContent');
		expect(editedXml).toContain('AC-FALLBACK');
		expect(JSON.stringify(acOrig.rawXml)).toBe(acRawBefore);

		const undoneBytes = await handler.save([{ ...originalSlide, isDirty: true }]);
		const undoneXml = await partXml(undoneBytes, LAYOUT_PATH);
		expect(undoneXml).toContain('AC-ORIG');
		expect(undoneXml).not.toContain('AC-EDITED');
		expect(undoneXml).toContain('<mc:AlternateContent');
		expect(undoneXml).toContain('AC-FALLBACK');
	});
});

describe('Slide Master view edits, undos, and copies', () => {
	it.each(['layout', 'master'] as const)(
		'restores original %s shape markup on undo and leaves original untouched when copied',
		async (kind) => {
			const { handler, data } = await openDeck();
			const master = data.slideMasters![0]!;
			const layout = master.layouts!.find((entry) => entry.path === LAYOUT_PATH)!;
			const target = kind === 'master' ? master : layout;
			const shapeName = kind === 'master' ? 'MasterBadge' : 'LayoutBadge';
			const shapeId = kind === 'master' ? '91' : '90';
			const origText = kind === 'master' ? 'MASTER-ORIG' : 'LAYOUT-ORIG';

			const origElements = target.elements!;
			const origShape = origElements.find((el) => el.name === shapeName)!;
			const origRawBefore = JSON.stringify(origShape.rawXml);

			const saveTarget = (elements: PptxElement[]) =>
				handler.save(
					data.slides,
					kind === 'master'
						? { slideMasters: [{ ...master, elements }] }
						: { slideLayouts: [{ ...layout, elements }] },
				);

			// 1. Edit shape and also add a copy with a different position and colour.
			const copy = duplicateElement(origShape);
			copy.x += 50;
			copy.y += 50;
			if ('text' in copy) copy.text = 'COPIED-TEXT';
			const editedElements = [
				...origElements.map((el) =>
					el === origShape && 'shapeStyle' in el && 'text' in el
						? {
								...el,
								text: 'VIEW-EDITED',
								shapeStyle: {
									...el.shapeStyle,
									fillMode: 'solid' as const,
									fillColor: '#123456',
									fillColorRef: undefined,
								},
							}
						: el,
				),
				copy,
			];

			const savedEdited = await saveTarget(editedElements);
			const editedXml = await partXml(savedEdited, target.path);
			expect(editedXml).toContain('VIEW-EDITED');
			expect(editedXml).toContain('COPIED-TEXT');
			expect(editedXml).toContain('123456');

			// Original undo snapshot rawXml must NOT have been mutated by either the edit or the copy.
			expect(JSON.stringify(origShape.rawXml)).toBe(origRawBefore);

			// 2. Undo back to the original elements and save again.
			const savedUndone = await saveTarget(origElements);
			const undoneXml = await partXml(savedUndone, target.path);
			expect(undoneXml).toContain(origText);
			expect(undoneXml).not.toContain('VIEW-EDITED');
			expect(undoneXml).not.toContain('COPIED-TEXT');
			expect(undoneXml).not.toContain('123456');
			const restoredSp = shapeBlockById(undoneXml, shapeId);
			expect(restoredSp).toContain('<a:schemeClr val="accent6"');
			expect(restoredSp).toContain('<a:lumMod val="20000"');
			expect(restoredSp).toContain('<a:lumOff val="80000"');
		},
	);
});
