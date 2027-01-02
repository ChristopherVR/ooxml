import { XMLValidator } from 'fast-xml-parser';
import JSZip from 'jszip';
import { findSharedOwnedParts } from '../../../../opc/part-ownership';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { PptxData } from '../../types/presentation';
import {
	deleteLayout,
	deleteSlideMaster,
	duplicateLayout,
	duplicateSlideMaster,
	insertLayout,
	insertSlideMaster,
	renameLayout,
	renameSlideMaster,
} from './master-layout-crud';
import { createSlideClipboardDeck } from '../../../__tests__/helpers/slide-clipboard-deck';
import { importSlidePackage } from './import-slide-package';
import { createLayout } from './layout-operations';
import { PresentationBuilder } from './PresentationBuilder';
import { at } from '../../../test-support/access';
import { roomLayoutName } from '../../utils/room-layout-name';

/** Every `p:sldMasterId` and `p:sldLayoutId` id in the package, which must be unique together. */
async function masterAndLayoutIds(zip: JSZip): Promise<string[]> {
	const ids: string[] = [];
	const parts = Object.keys(zip.files).filter(
		(name) => name === 'ppt/presentation.xml' || /^ppt\/slideMasters\/[^/]+\.xml$/.test(name),
	);
	for (const path of parts) {
		const xml = await zip.file(path)!.async('string');
		for (const match of xml.matchAll(/<p:(?:sldMasterId|sldLayoutId)\s(?:[^>]*?\s)?id="(\d+)"/g))
			ids.push(match[1]!);
	}
	return ids;
}

async function freshPresentation(): Promise<{ handler: PptxHandler; data: PptxData }> {
	const { handler, data } = await PresentationBuilder.create();
	return { handler, data };
}

/** Every slideLayout/slideMaster part path actually present in the saved ZIP. */
async function partPaths(handler: PptxHandler, data: PptxData, pattern: RegExp): Promise<string[]> {
	const JSZip = (await import('jszip')).default;
	const bytes = await handler.save(data.slides);
	const zip = await JSZip.loadAsync(bytes);
	const paths: string[] = [];
	zip.forEach((relativePath) => {
		if (pattern.test(relativePath)) {
			paths.push(relativePath);
		}
	});
	return paths;
}

describe('master-layout-crud: layouts', () => {
	describe('duplicateLayout', () => {
		it('deep-copies a layout under the same master with a suffixed name', async () => {
			const { handler, data } = await freshPresentation();
			const source = at(data.slideMasters!, 0).layouts!.find((l) => l.name === 'Title Slide')!;

			const result = await duplicateLayout(handler, data, source.path);
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			expect(result.layoutId).not.toBe(source.path);

			const master = at(result.data.slideMasters!, 0);
			const duplicated = master.layouts!.find((l) => l.path === result.layoutId);
			expect(duplicated?.name).toBe('Title Slide 2');
			// The source layout is untouched.
			expect(master.layouts!.some((l) => l.name === 'Title Slide')).toBeTruthy();

			// The result is a valid package that saves and re-loads cleanly again.
			const bytes = await result.handler.save(result.data.slides);
			expect(bytes.byteLength).toBeGreaterThan(0);
		});

		it('returns notFound for an unknown layout id', async () => {
			const { handler, data } = await freshPresentation();
			const result = await duplicateLayout(handler, data, 'ppt/slideLayouts/nope.xml');
			expect(result).toStrictEqual({ ok: false, reason: 'notFound' });
		});
	});

	describe('deleteLayout', () => {
		it('removes an unused layout and prunes sldLayoutIdLst', async () => {
			const { handler, data } = await freshPresentation();
			const target = at(data.slideMasters!, 0).layouts!.find((l) => l.name === 'Blank')!;
			const beforeCount = at(data.slideMasters!, 0).layouts!.length;

			const result = await deleteLayout(handler, data, target.path);
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			const master = at(result.data.slideMasters!, 0);
			expect(master.layouts!).toHaveLength(beforeCount - 1);
			expect(master.layouts!.some((l) => l.path === target.path)).toBeFalsy();

			const layoutParts = await partPaths(
				result.handler,
				result.data,
				/^ppt\/slideLayouts\/slideLayout\d+\.xml$/,
			);
			expect(layoutParts).not.toContain(target.path);

			// Re-saving after the delete still produces well-formed XML.
			const zip = await (
				await import('jszip')
			).default.loadAsync(await result.handler.save(result.data.slides));
			const masterXml = await zip.file(master.path)?.async('string');
			expect(XMLValidator.validate(masterXml!)).toBeTruthy();
		});

		it('refuses to delete a layout a slide references', async () => {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			const target = at(data.slideMasters!, 0).layouts!.find((l) => l.name === 'Blank')!;
			data.slides.push(createSlide('Blank').build());

			const result = await deleteLayout(handler, data, target.path);
			expect(result).toStrictEqual({ ok: false, reason: 'inUse' });

			// As it is called in a shared session, where nobody says which layout it is.
			data.slides[0]!.layoutPath = roomLayoutName({
				tag: 'a1b2c3d4',
				path: target.path,
				isUntold: true,
			});
			expect(await deleteLayout(handler, data, target.path)).toStrictEqual(result);
		});

		it('returns notFound for an unknown layout id', async () => {
			const { handler, data } = await freshPresentation();
			const result = await deleteLayout(handler, data, 'ppt/slideLayouts/nope.xml');
			expect(result).toStrictEqual({ ok: false, reason: 'notFound' });
		});
	});

	describe('renameLayout', () => {
		it('renames a layout and the change survives a reload', async () => {
			const { handler, data } = await freshPresentation();
			const target = at(data.slideMasters!, 0).layouts!.find((l) => l.name === 'Blank')!;

			const result = await renameLayout(handler, data, target.path, 'My Blank');
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			const master = at(result.data.slideMasters!, 0);
			expect(master.layouts!.find((l) => l.path === target.path)?.name).toBe('My Blank');
		});

		it.each([' Review Layout ', '   '])(
			'preserves native layout name %j through cold reopen',
			async (name) => {
				const { handler, data } = await freshPresentation();
				const target = at(data.slideMasters!, 0).layouts!.find((l) => l.name === 'Blank')!;
				const result = await renameLayout(handler, data, target.path, name);
				if (!result.ok) {
					throw new Error('Could not rename the layout');
				}
				const zip = await JSZip.loadAsync(await result.handler.save(result.data.slides), {
					checkCRC32: true,
				});
				const cold = new PptxHandler();
				const loaded = await cold.load(await zip.generateAsync({ type: 'arraybuffer' }));
				expect(at(loaded.slideMasters!, 0).layouts!.find((l) => l.path === target.path)?.name).toBe(
					name,
				);
				expect(loaded.layoutOptions?.find((l) => l.path === target.path)?.name).toBe(name);
			},
		);
	});

	describe('insertLayout', () => {
		it('adds a default layout when no definition is supplied', async () => {
			const { handler, data } = await freshPresentation();
			const beforeCount = at(data.slideMasters!, 0).layouts!.length;
			const masterId = at(data.slideMasters!, 0).path;

			const result = await insertLayout(handler, data, masterId);
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			const master = at(result.data.slideMasters!, 0);
			expect(master.layouts!).toHaveLength(beforeCount + 1);
			expect(master.layouts!.some((l) => l.path === result.layoutId)).toBeTruthy();
		});

		it('returns notFound for an unknown master id', async () => {
			const { handler, data } = await freshPresentation();
			const result = await insertLayout(handler, data, 'ppt/slideMasters/nope.xml');
			expect(result).toStrictEqual({ ok: false, reason: 'notFound' });
		});
	});
});

describe('master-layout-crud: slide masters', () => {
	describe('insertSlideMaster', () => {
		it('adds a second master with the standard 11 layouts', async () => {
			const { handler, data } = await freshPresentation();
			const result = await insertSlideMaster(handler, data);
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			expect(result.data.slideMasters!).toHaveLength(2);
			const newMaster = result.data.slideMasters!.find((m) => m.path === result.masterId)!;
			expect(newMaster.layouts!).toHaveLength(11);
			// Its own copy of the first master's theme: PowerPoint refuses two masters on one theme.
			const firstTheme = at(data.slideMasters!, 0).themePath!;
			expect(newMaster.themePath).toBeDefined();
			expect(newMaster.themePath).not.toBe(firstTheme);

			const zip = await (
				await import('jszip')
			).default.loadAsync(await result.handler.save(result.data.slides));
			const masterXml = await zip.file(result.masterId)?.async('string');
			expect(XMLValidator.validate(masterXml!)).toBeTruthy();
			expect(await zip.file(newMaster.themePath!)!.async('string')).toBe(
				await zip.file(firstTheme)!.async('string'),
			);
			expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
			const ids = await masterAndLayoutIds(zip);
			expect(new Set(ids).size).toBe(ids.length);
		});
	});

	describe('duplicateSlideMaster', () => {
		it('deep-copies a master and its layouts with a numeric-prefix name', async () => {
			const { handler, data } = await freshPresentation();
			const sourceId = at(data.slideMasters!, 0).path;
			const sourceLayoutCount = at(data.slideMasters!, 0).layouts!.length;

			const result = await duplicateSlideMaster(handler, data, sourceId);
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			expect(result.data.slideMasters!).toHaveLength(2);
			const duplicated = result.data.slideMasters!.find((m) => m.path === result.masterId)!;
			expect(duplicated.layouts!).toHaveLength(sourceLayoutCount);
			expect(duplicated.name).toBe('1_Office Theme');
			// The copy owns its theme and layouts, under ids no other master or layout uses.
			expect(duplicated.themePath).not.toBe(at(data.slideMasters!, 0).themePath);
			const zip = await (
				await import('jszip')
			).default.loadAsync(await result.handler.save(result.data.slides));
			expect(await findSharedOwnedParts(zip)).toStrictEqual([]);
			const ids = await masterAndLayoutIds(zip);
			expect(ids).toHaveLength(2 + 2 * sourceLayoutCount);
			expect(new Set(ids).size).toBe(ids.length);
		});

		it('returns notFound for an unknown master id', async () => {
			const { handler, data } = await freshPresentation();
			const result = await duplicateSlideMaster(handler, data, 'ppt/slideMasters/nope.xml');
			expect(result).toStrictEqual({ ok: false, reason: 'notFound' });
		});
	});

	describe('deleteSlideMaster', () => {
		it('refuses to delete the only master', async () => {
			const { handler, data } = await freshPresentation();
			const result = await deleteSlideMaster(handler, data, at(data.slideMasters!, 0).path);
			expect(result).toStrictEqual({ ok: false, reason: 'lastMaster' });
		});

		it('refuses to delete a master a slide still uses via one of its layouts', async () => {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			const inserted = await insertSlideMaster(handler, data);
			expect(inserted.ok).toBeTruthy();
			if (!inserted.ok) {
				return;
			}
			const newMaster = inserted.data.slideMasters!.find((m) => m.path === inserted.masterId)!;
			const layoutOnNewMaster = at(newMaster.layouts!, 0);
			inserted.data.slides.push(createSlide().build());
			at(inserted.data.slides, 0).layoutPath = layoutOnNewMaster.path;

			const result = await deleteSlideMaster(inserted.handler, inserted.data, inserted.masterId);
			expect(result).toStrictEqual({ ok: false, reason: 'inUse' });
		});

		it('removes an unused master and its layouts, pruning sldMasterIdLst', async () => {
			const { handler, data } = await freshPresentation();
			const inserted = await insertSlideMaster(handler, data);
			expect(inserted.ok).toBeTruthy();
			if (!inserted.ok) {
				return;
			}

			const result = await deleteSlideMaster(inserted.handler, inserted.data, inserted.masterId);
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			expect(result.data.slideMasters!).toHaveLength(1);
			expect(result.data.slideMasters!.some((m) => m.path === inserted.masterId)).toBeFalsy();

			const masterParts = await partPaths(
				result.handler,
				result.data,
				/^ppt\/slideMasters\/slideMaster\d+\.xml$/,
			);
			expect(masterParts).not.toContain(inserted.masterId);

			// Nothing leads to it any more.
			const zip = await JSZip.loadAsync(await result.handler.save(result.data.slides));
			const text = (path: string) => zip.file(path)!.async('string');
			expect((await text('ppt/presentation.xml')).match(/<p:sldMasterId\b/gu)).toHaveLength(1);
			for (const path of ['ppt/_rels/presentation.xml.rels', '[Content_Types].xml'])
				expect(await text(path)).not.toContain(inserted.masterId.replace(/^ppt\//u, ''));
		});

		it('refuses to delete a master with a layout in use that the loaded model lacks', async () => {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			const inserted = await insertSlideMaster(handler, data);
			if (!inserted.ok) throw new Error(inserted.reason);
			const { masterId } = inserted;
			const layouts = inserted.data.slideMasters!.find(({ path }) => path === masterId)!.layouts!;
			inserted.data.slides.push({ ...createSlide().build(), layoutPath: at(layouts, 0).path });
			// A layout of a shared session comes into the package, and into the model with the next load.
			const slideMasters = inserted.data.slideMasters!.map((master) =>
				master.path === masterId
					? {
							...master,
							layouts: layouts.slice(1),
							layoutPaths: layouts.slice(1).map((l) => l.path),
						}
					: master,
			);

			const result = await deleteSlideMaster(
				inserted.handler,
				{ ...inserted.data, slideMasters },
				masterId,
			);
			expect(result).toStrictEqual({ ok: false, reason: 'inUse' });
		});
	});

	describe('renameSlideMaster', () => {
		it('renames a master and the change survives a reload', async () => {
			const { handler, data } = await freshPresentation();
			const masterId = at(data.slideMasters!, 0).path;

			const result = await renameSlideMaster(handler, data, masterId, 'Corporate Theme');
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			expect(result.data.slideMasters!.find((m) => m.path === masterId)?.name).toBe(
				'Corporate Theme',
			);
		});
	});
});

describe('master-layout-crud: master and layout ids', () => {
	/** Every `sldMasterId` and `sldLayoutId` in the saved package, in one list. */
	async function masterAndLayoutIds(bytes: Uint8Array): Promise<string[]> {
		const zip = await (await import('jszip')).default.loadAsync(bytes);
		const parts = Object.keys(zip.files).filter(
			(path) =>
				path === 'ppt/presentation.xml' || /^ppt\/slideMasters\/slideMaster\d+\.xml$/u.test(path),
		);
		const xml = (await Promise.all(parts.map((path) => zip.file(path)!.async('string')))).join('');
		return [...xml.matchAll(/<p:sld(?:Master|Layout)Id[^>]*?\sid="(\d+)"/gu)].map(
			(match) => match[1]!,
		);
	}

	it('keeps every master and layout id unique through inserts and duplicates, so slides still paste', async () => {
		let { handler, data } = await freshPresentation();
		const commands = [
			() => insertLayout(handler, data, at(data.slideMasters!, 0).path),
			() => insertSlideMaster(handler, data),
			() => duplicateSlideMaster(handler, data, at(data.slideMasters!, 0).path),
		];
		for (const command of commands) {
			const result = await command();
			expect(result.ok).toBeTruthy();
			if (!result.ok) {
				return;
			}
			({ handler, data } = result);
		}
		const bytes = await handler.save(data.slides);
		const ids = await masterAndLayoutIds(bytes);

		expect(ids.length).toBeGreaterThan(3);
		expect(new Set(ids).size).toBe(ids.length);
		expect(ids.every((id) => Number(id) >= 2147483648)).toBeTruthy();
		const pasted = await importSlidePackage(bytes, await createSlideClipboardDeck(true));
		expect(pasted.slidePaths.length).toBeGreaterThan(0);
	});
});

describe('master-layout-crud: the slides of the editor', () => {
	it('keep their parts, ids and custom shows in the new handler', async () => {
		const { handler, data, createSlide } = await PresentationBuilder.create();
		data.slides.push(createSlide('Blank').addText('One').build());
		const added = { ...createSlide('Blank').addText('Added').build(), id: 'new-slide', rId: '' };
		const deleted = { ...createSlide('Blank').addText('Gone').build(), id: 'gone', rId: '' };
		data.slides.push(added, deleted);
		await handler.save(data.slides);
		data.slides.pop();
		const customShows = [{ id: '0', name: 'Show', slideRIds: [added.rId] }];
		const read = async (bytes: Uint8Array) => {
			const zip = await JSZip.loadAsync(bytes);
			const xml = await zip.file('ppt/presentation.xml')!.async('string');
			const slides = Object.keys(zip.files).filter((name) => /^ppt\/slides\/[^/]+$/u.test(name));
			return { xml: /<p:sldIdLst>[\s\S]*<\/p:custShowLst>/u.exec(xml)?.[0], slides };
		};
		const before = await read(await handler.save(data.slides, { customShows }));
		const layout = data.slideMasters![0]!.layouts![0]!;

		const result = await renameLayout(handler, data, layout.path, 'Renamed');
		if (!result.ok) throw new Error(result.reason);
		expect(await read(await result.handler.save(data.slides, { customShows }))).toEqual(before);
		expect(added.id).toBe('new-slide');
		expect(await result.handler.getAvailableLayoutsForSlide(1, data.slides)).not.toEqual([]);

		// A slide deleted before the rename comes back with its text.
		const undone = await result.handler.save([...data.slides, deleted], { customShows });
		const reopened = await new PptxHandler().load(undone.slice().buffer as ArrayBuffer);
		expect(reopened.slides).toHaveLength(3);
		expect(reopened.slides[2]!.elements).toContainEqual(expect.objectContaining({ text: 'Gone' }));
	});

	const PIXEL =
		'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
	const sectionId = '{6B1E1E9A-0B6C-4B0D-9D3E-0C2A54B7A001}';

	it.each(['createLayout', 'renameLayout'])(
		'are found when the caller goes on with the slides that %s returned',
		async (command) => {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			const picture = createSlide('Blank').addText('Picture').build();
			picture.backgroundImage = PIXEL;
			picture.notes = 'Spoken';
			data.slides.push(createSlide('Blank').addText('One').build(), picture);
			data.slides.push({ ...createSlide('Blank').addText('Added').build(), id: 'new-slide' });
			data.slides[2]!.rId = '';
			await handler.save(data.slides);
			const options = {
				customShows: [{ id: '0', name: 'Show', slideRIds: data.slides.map(({ rId }) => rId) }],
				sections: [{ id: sectionId, name: 'All', slideIds: ['256', '257', '258'] }],
			};
			const before = await contents(await handler.save(data.slides, options));
			expect(before.slides).toHaveLength(3);
			expect(before.pictures).toHaveLength(1);

			const layout = data.slideMasters![0]!.layouts![0]!;
			const result =
				command === 'createLayout'
					? await createLayout(handler, data, { name: 'Made' })
					: await renameLayout(handler, data, layout.path, 'Made');
			if (!('data' in result)) throw new Error(result.reason);
			const copies = result.data.slides.map((slide) => ({ ...slide }));
			for (const slides of [result.data.slides, copies]) {
				expect(await contents(await result.handler.save(slides, options))).toEqual(before);
			}
		},
	);

	/** The slides of a package with what they point at, and the lists that name them. */
	async function contents(bytes: Uint8Array) {
		const zip = await JSZip.loadAsync(bytes);
		const names = (pattern: RegExp) =>
			Object.keys(zip.files)
				.filter((name) => pattern.test(name))
				.sort();
		const xml = await zip.file('ppt/presentation.xml')!.async('string');
		const { slides } = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
		return {
			slides: names(/^ppt\/slides\/[^/]+$/u),
			notes: names(/^ppt\/notesSlides\/[^/]+$/u),
			pictures: names(/^ppt\/media\/[^/]+$/u),
			ids: [...xml.matchAll(/<p:sldId\b[^>]*>|<p14:sldId\b[^>]*>|<p:sld\b[^>]*>/gu)].map(String),
			read: slides.map((slide) => [slide.notes, Boolean(slide.backgroundImage)]),
		};
	}

	it('lose an undone first background of a layout, also after a rename', async () => {
		const { handler, data } = await freshPresentation();
		const slideMasters = data.slideMasters!;
		const layout = slideMasters[0]!.layouts![0]!;
		const before = layout.backgroundColor;
		const background = async (bytes: Uint8Array) =>
			/<p:bg>[\s\S]*<\/p:bg>/u.exec(
				await (await JSZip.loadAsync(bytes)).file(layout.path)!.async('string'),
			)?.[0];
		const original = await background(await handler.save(data.slides, { slideMasters }));
		layout.backgroundColor = '#12AB34';
		expect(await background(await handler.save(data.slides, { slideMasters }))).toContain('12AB34');
		const result = await renameLayout(handler, data, layout.path, 'Renamed');
		if (!result.ok) throw new Error(result.reason);
		if (before === undefined) delete layout.backgroundColor;
		else layout.backgroundColor = before;
		const undone = await result.handler.save(data.slides, { slideMasters });
		expect(await background(undone)).toBe(original);
	});
});
