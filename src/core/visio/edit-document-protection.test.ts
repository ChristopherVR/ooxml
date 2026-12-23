import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { createVsdx } from './create-document';
import { visioProtectionRefusal } from './document-protection';
import { editVsdx } from './edit';
import type { VisioEdit } from './edit-commands';
import { parseVsdx } from './parser';
import { snapshotEdits } from './ui/edit-commands';

const edit = (fields: Record<string, unknown>) =>
	({ type: 'set-document-protection', ...fields }) as VisioEdit;
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/document.xml')!.async('string');

it('stores what Protect Document covers the way Visio 16 does, and releases it again', async () => {
	const bytes = await createVsdx();
	expect((await parseVsdx(bytes)).protection).toBeUndefined();
	const saved = await editVsdx(bytes, [
		edit({ shapes: true, backgrounds: true }),
		{ type: 'set-snap-glue', dynamicGrid: false },
	]);
	expect(saved.changedParts).toEqual(['visio/document.xml']);
	expect(await documentXml(saved.bytes)).toContain(
		'<DynamicGridEnabled>0</DynamicGridEnabled><ProtectShapes>1</ProtectShapes><ProtectBkgnds>1</ProtectBkgnds>',
	);
	expect((await parseVsdx(saved.bytes)).protection).toEqual({ shapes: true, backgrounds: true });
	const released = await editVsdx(saved.bytes, [edit({ shapes: false, styles: true })]);
	expect(await documentXml(released.bytes)).toContain(
		'<ProtectStyles>1</ProtectStyles><ProtectShapes>0</ProtectShapes><ProtectBkgnds>1</ProtectBkgnds>',
	);
	expect((await parseVsdx(released.bytes)).protection).toEqual({ styles: true, backgrounds: true });
	expect((await editVsdx(released.bytes, [edit({ styles: true })])).changedParts).toEqual([]);
});

it('refuses an empty command and values that are not boolean', () => {
	for (const bad of [edit({}), edit({ shapes: 1 }), edit({ other: true })])
		expect(() => snapshotEdits([bad])).toThrow();
});

it('names the edits a protected drawing refuses', () => {
	const pages = [
		{ id: '0', isBackground: false, backgroundPageId: '1' },
		{ id: '1', isBackground: true },
	];
	const refusal = (protection: object, ...edits: { type: string; pageId?: string }[]) =>
		visioProtectionRefusal({ pages, protection }, edits);
	const all = { styles: true, shapes: true, backgrounds: true, masters: true };
	expect(refusal(all, { type: 'delete-page', pageId: '1' })).toMatch(/background pages/);
	expect(refusal(all, { type: 'set-page-decoration', pageId: '0' })).toMatch(/background pages/);
	expect(refusal(all, { type: 'edit-document-master' })).toMatch(/masters/);
	expect(refusal(all, { type: 'delete-shape', pageId: '0' }, edit({ shapes: false }))).toBe(
		undefined,
	);
	expect(refusal({}, { type: 'delete-page', pageId: '1' })).toBeUndefined();
});
