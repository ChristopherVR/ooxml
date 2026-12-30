// Someone who joins a shared drawing must get a package that opens, whatever they had open before.
// The drawing was saved by Visio: its package names a thumbnail, which stays on the author's
// device, and its pages name the master they use.
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createVsdx, editVsdx, parseVsdx } from '../index';
import { type DrawingBinding, bindDrawingSession } from './bind';
import { MASTER_TYPE, parseRelationships, resolveTarget } from './package';
import { sharedDrawing } from './schema';
import { snapshotDrawing } from './snapshot';
import { convergeStable, joinFrom, seedPeer } from './test-support/doc-peers';
import { addMaster } from './test-support/masters';
import { makeEditor } from './test-support/peers';
import { bindDrawingSession as bindReleased } from './test-support/released/bind';
import { writeSharedDrawing } from './write';

const drawing = (): Uint8Array =>
	new Uint8Array(
		readFileSync(new URL('../__fixtures__/group-glued-connector.vsdx', import.meta.url)),
	);
const bindings: DrawingBinding[] = [];
afterEach(() => {
	for (const binding of bindings.splice(0)) binding.dispose();
});

async function member(seed: Uint8Array | undefined, room?: Y.Doc, released = false) {
	const doc = new Y.Doc();
	if (room) Y.applyUpdate(doc, Y.encodeStateAsUpdate(room), 'network');
	const side = makeEditor(seed);
	const errors: unknown[] = [];
	const bind = (released ? bindReleased : bindDrawingSession) as typeof bindDrawingSession;
	const binding = bind(
		{ doc, synced: true, canWrite: () => true, on: () => () => undefined },
		side.editor,
		{ onError: (error) => errors.push(error) },
	);
	bindings.push(binding);
	await binding.idle();
	expect(errors).toEqual([]);
	return { doc, side, binding };
}

const masterRels = 'visio/masters/_rels/masters.xml.rels';
const pageRels = 'visio/pages/_rels/page1.xml.rels';
const master = 'visio/masters/master1.xml';

/** Keep the native master ID (2), but give the only master a part number of 7. */
async function sparse() {
	const zip = await JSZip.loadAsync(drawing());
	for (const path of ['[Content_Types].xml', masterRels, pageRels]) {
		const xml = await zip.file(path)!.async('string');
		zip.file(path, xml.replaceAll('master1.xml', 'master7.xml'));
	}
	zip.file('visio/masters/master7.xml', await zip.file(master)!.async('uint8array'));
	zip.remove(master);
	return zip;
}

async function opens(bytes: Uint8Array) {
	const model = await parseVsdx(bytes);
	const page = model.pages[0]!;
	expect(page.shapes.map((s) => s.id)).toEqual(['3', '4', '5']);
	expect(page.shapes[2]!.masterId).toBe('2');
	expect(page.connectors.map((c) => [c.fromShapeId, c.toShapeId]).sort()).toEqual([
		['5', '1'],
		['5', '3'],
	]);
	const zip = await JSZip.loadAsync(bytes);
	const related = async (path: string) =>
		parseRelationships(await zip.file(path)!.async('string')).filter(
			(r) => !r.external && r.type === MASTER_TYPE,
		);
	const links = await related(pageRels);
	const masters = await related(masterRels);
	expect(links).toHaveLength(1);
	const target = resolveTarget('visio/pages', links[0]!.target);
	expect(target).toBe(resolveTarget('visio/masters', masters.find((r) => r.id === 'rId1')!.target));
	expect(await zip.file(target)!.async('string')).toContain('MasterContents');
}

describe('joining a drawing that Visio saved', () => {
	it('keeps source targets for saved-version merges when publishing the room copy', async () => {
		const bytes = await (await sparse()).generateAsync({ type: 'uint8array' });
		const author = await seedPeer(bytes);
		const source = await snapshotDrawing(bytes, author.keys);
		author.doc.transact(() => writeSharedDrawing(author.shared, source, author.keys));
		expect(source.pages[0]!.rels).toContain('../masters/master7.xml');
		const body = author.shared.bodies.get(source.pages[0]!.key) as { rels: string };
		expect(body.rels).toContain('../masters/master1.xml');
	});
	it('creates an empty windows part for Visio without sharing a peer’s view or thumbnail', async () => {
		const path = 'visio/windows.xml';
		const empty = '<Windows xmlns="http://schemas.microsoft.com/office/visio/2012/main"/>';
		const author = await member(drawing());
		expect(sharedDrawing(author.doc).parts.has(path)).toBe(false);
		const fresh = await member(undefined, author.doc);
		expect(await fresh.side.text(path)).toBe(empty);
		expect(await fresh.side.binary('docProps/thumbnail.emf')).toBeUndefined();
		expect(await fresh.side.text('[Content_Types].xml')).toContain(
			'application/vnd.ms-visio.windows+xml',
		);
		expect(await fresh.side.text('visio/_rels/document.xml.rels')).toContain(
			'Target="windows.xml"',
		);
		const other = await createVsdx();
		const own = await (await JSZip.loadAsync(other)).file(path)!.async('string');
		expect(own).not.toBe(await author.side.text(path));
		const joined = await member(other, author.doc);
		expect(await joined.side.text(path)).toBe(own);
		await joined.side.edit({ type: 'rename-page', pageId: '0', name: 'Review' });
		await joined.binding.idle();
		expect(sharedDrawing(joined.doc).parts.has(path)).toBe(false);
		const late = await member(undefined, joined.doc);
		expect(await late.side.text(path)).toBe(empty);
	});
	it.each(['nothing', 'a new drawing', 'the same drawing', 'an earlier release'])(
		'keeps the master of a glued line through a join and save with %s',
		async (previous) => {
			const bytes = await (await sparse()).generateAsync({ type: 'uint8array' });
			await opens(bytes);
			const author = await member(bytes);
			// The older client also needs a local thumbnail for Visio's root relationship.
			const local =
				previous === 'a new drawing'
					? await createVsdx()
					: previous === 'the same drawing'
						? bytes
						: previous === 'an earlier release'
							? drawing()
							: undefined;
			const joined = await member(local, author.doc, previous === 'an earlier release');
			await opens(joined.side.bytes);
			const again = await editVsdx(joined.side.bytes, [
				{ type: 'rename-page', pageId: '0', name: 'Review' },
			]);
			await opens(again.bytes);
			const late = await member(undefined, (await member(again.bytes)).doc);
			await opens(late.side.bytes);
		},
	);
	it('can join a one-master room written without master keys', async () => {
		const zip = await sparse();
		const author = await seedPeer(await zip.generateAsync({ type: 'uint8array' }));
		const page = author.keys.findPage('0')!;
		const body = author.shared.bodies.get(page) as { shell: string };
		author.shared.bodies.set(page, {
			shell: body.shell,
			rels: await zip.file(pageRels)!.async('string'),
		});
		await opens((await joinFrom(author, 'late')).bytes);
	});
	it('follows a master past a name collision without taking another part or external link', async () => {
		const zip = await sparse();
		zip.file(master, '<Other/>');
		const other =
			'<Relationship Id="url" Type="' +
			MASTER_TYPE +
			'" TargetMode="External" Target="https://example.org/master7.xml"/>';
		const xml = (await zip.file(pageRels)!.async('string')).replace(
			'</Relationships>',
			other + '</Relationships>',
		);
		zip.file(pageRels, xml.replace('../masters/master7.xml', '/visio/masters/master7.xml'));
		const author = await seedPeer(await zip.generateAsync({ type: 'uint8array' }));
		const joined = await joinFrom(author, 'joined');
		await opens(joined.bytes);
		expect(await joined.text(master)).toBe('<Other/>');
		expect(await joined.text(pageRels)).toContain(other);
		await convergeStable(author, joined);
		await opens(author.bytes);
		await opens(joined.bytes);
	});
	it('targets the right master when a second master moves ahead of it', async () => {
		const zip = await sparse();
		await addMaster(zip, { id: '3', unique: '{another}' });
		const author = await seedPeer(await zip.generateAsync({ type: 'uint8array' }));
		const other = await joinFrom(author, 'other');
		await other.patch(async (z) => {
			const path = 'visio/masters/masters.xml';
			const list = await z.file(path)!.async('string');
			z.file(
				path,
				list.replace(/(<Master\s[\s\S]*?<\/Master>)(<Master\s[\s\S]*?<\/Master>)/, '$2$1'),
			);
		});
		await convergeStable(author, other);
		for (const peer of [author, other, await joinFrom(other, 'late')]) {
			const list = (await peer.text('visio/masters/masters.xml'))!;
			expect(list.indexOf('M3')).toBeLessThan(list.indexOf('Dynamic connector'));
			const links = parseRelationships(await peer.text(pageRels));
			const target = resolveTarget('visio/pages', links[0]!.target);
			expect(await peer.text(target)).toContain('PinX');
			expect((await peer.model()).pages[0]!.shapes[2]!.masterId).toBe('2');
		}
	});
	it.each([
		['nothing', async () => undefined],
		['a new drawing', async () => createVsdx()],
		['the same drawing', async () => drawing()],
	])('opens for someone who had %s open', async (_, seed) => {
		const author = await member(drawing());
		const joined = await member(await seed(), author.doc);
		await expect.poll(() => joined.side.applied).toBeGreaterThan(0);
		const page = (await parseVsdx(joined.side.bytes)).pages[0]!;
		expect(page.shapes.map((shape) => shape.id)).toEqual(
			(await parseVsdx(drawing())).pages[0]!.shapes.map((shape) => shape.id),
		);
	});
});
