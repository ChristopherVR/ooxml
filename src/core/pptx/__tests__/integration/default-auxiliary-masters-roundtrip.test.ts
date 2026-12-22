import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement } from '../../core/types';
import {
	createDefaultHandoutMaster,
	createDefaultNotesMaster,
} from '../../core/utils/auxiliary-master-defaults';

const now = new Date(2026, 4, 7);
const frame = ({ placeholderType, xEmu, yEmu, widthEmu, heightEmu }: PptxElement) => ({
	placeholderType,
	xEmu,
	yEmu,
	widthEmu,
	heightEmu,
});
const textOf = (element: PptxElement | undefined) =>
	element && 'text' in element ? element.text : undefined;

async function blankDeck() {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').build());
	return { handler, data };
}

describe('default notes and handout masters', () => {
	it.each([
		['notesMaster', createDefaultNotesMaster],
		['handoutMaster', createDefaultHandoutMaster],
	] as const)('takes an undone background of a %s out of the file again', async (kind, create) => {
		const { handler, data } = await blankDeck();
		const master = create({
			notesWidthEmu: data.notesWidthEmu,
			notesHeightEmu: data.notesHeightEmu,
			now,
		});
		const path = `ppt/${kind}s/${kind}1.xml`;
		const save = async (backgroundColor: string | undefined) => {
			const bytes = await handler.save(data.slides, { [kind]: { ...master, backgroundColor } });
			const xml = await (await JSZip.loadAsync(bytes)).file(path)!.async('string');
			return /<p:bg>[\s\S]*<\/p:bg>/u.exec(xml)?.[0];
		};
		const before = await save(master.backgroundColor);
		expect(await save('#DDEEFF')).toContain('DDEEFF');
		expect(await save(master.backgroundColor)).toBe(before);
	});

	it.each([
		['notesMaster', createDefaultNotesMaster, 6],
		['handoutMaster', createDefaultHandoutMaster, 4],
	] as const)(
		'writes an edited default %s and reads the edit back',
		async (kind, create, count) => {
			const { handler, data } = await blankDeck();
			const page = {
				notesWidthEmu: data.notesWidthEmu,
				notesHeightEmu: data.notesHeightEmu,
				now,
			};
			const master = create(page);
			expect(master.elements).toHaveLength(count);
			const [header, ...rest] = master.elements!;
			const footer = rest.find((element) => element.placeholderType === 'ftr')!;
			const edited = {
				...master,
				backgroundColor: '#DDEEFF',
				elements: master.elements!.map((element) =>
					element === footer
						? ({
								...element,
								y: element.y - 40,
								text: 'Printed for the board',
								textSegments: [{ text: 'Printed for the board', style: { fontSize: 16 } }],
							} as PptxElement)
						: element,
				),
			};
			const saved = await handler.save(data.slides, { [kind]: edited });
			const reopened = await new PptxHandler().load(saved.buffer as ArrayBuffer);
			const loaded = reopened[kind]!;
			expect(loaded.backgroundColor).toBe('#DDEEFF');
			expect(loaded.elements).toHaveLength(count);
			expect(frame(loaded.elements![0]!)).toEqual(frame(header!));
			const loadedFooter = loaded.elements!.find((element) => element.placeholderType === 'ftr');
			expect(textOf(loadedFooter)).toBe('Printed for the board');
			expect(loadedFooter!.y).toBeCloseTo(footer.y - 40, 0);
			const number = loaded.elements!.find((element) => element.placeholderType === 'sldnum');
			expect(number).toMatchObject({ textSegments: [{ fieldType: 'slidenum' }] });

			const zip = await JSZip.loadAsync(saved);
			const folder = kind === 'notesMaster' ? 'notesMasters' : 'handoutMasters';
			const rels = await zip.file(`ppt/${folder}/_rels/${kind}1.xml.rels`)!.async('string');
			expect(rels).not.toContain('theme1.xml');
			expect(await zip.file('ppt/presentation.xml')!.async('string')).toContain(`p:${kind}Id`);
		},
	);

	it('keeps the slide picture from being rotated or stretched after an edit', async () => {
		const { handler, data } = await blankDeck();
		const master = createDefaultNotesMaster({ now });
		const elements = master.elements!.map((element) => ({ ...element, x: element.x + 10 }));
		const saved = await handler.save(data.slides, { notesMaster: { ...master, elements } });
		const zip = await JSZip.loadAsync(saved);
		const xml = await zip.file('ppt/notesMasters/notesMaster1.xml')!.async('string');
		const locks = xml.match(/<a:spLocks[^>]*noRot="1"[^>]*>/gu);
		expect(locks).toHaveLength(1);
		expect(locks![0]).toMatch(/noChangeAspect="1"/u);
	});

	it('keeps the five text levels of the notes body', async () => {
		const { handler, data } = await blankDeck();
		const saved = await handler.save(data.slides, {
			notesMaster: createDefaultNotesMaster({ now }),
		});
		const xml = await (
			await JSZip.loadAsync(saved)
		)
			.file('ppt/notesMasters/notesMaster1.xml')!
			.async('string');
		for (let level = 1; level < 5; level += 1)
			expect(xml).toMatch(new RegExp(`lvl="${level}"`, 'u'));
		expect(xml).toContain('<p:notesStyle>');
		const loaded = await new PptxHandler().load(saved.buffer as ArrayBuffer);
		expect(loaded.notesMaster?.notesStyle?.[1]).toMatchObject({ marginLeft: 48, fontSize: 16 });
	});

	it('scales the frames to a different notes page', () => {
		const master = createDefaultNotesMaster({ notesWidthEmu: 13716000, notesHeightEmu: 9144000 });
		const body = master.elements!.find((element) => element.placeholderType === 'body')!;
		expect(frame(body)).toMatchObject({ xEmu: 1371600, widthEmu: 10972800, yEmu: 4400550 });
	});

	it('gives a page made for new speaker notes its slide picture', async () => {
		const { handler, data } = await blankDeck();
		data.slides[0]!.notes = 'Say this';
		const saved = await handler.save(data.slides);
		const reopened = await new PptxHandler().load(saved.buffer as ArrayBuffer);
		expect(reopened.slides[0]!.notes).toBe('Say this');
		const page = await (
			await JSZip.loadAsync(saved)
		)
			.file('ppt/notesSlides/notesSlide1.xml')!
			.async('string');
		expect(page.match(/<p:ph type="\w+"/gu)).toEqual(['<p:ph type="sldImg"', '<p:ph type="body"']);
		expect(reopened.notesMaster?.elements).toHaveLength(6);
	});

	it('resolves a notes master through its own theme, not the slide theme', async () => {
		const { handler, data } = await blankDeck();
		const saved = await handler.save(data.slides, {
			notesMaster: createDefaultNotesMaster({ now }),
		});
		const zip = await JSZip.loadAsync(saved);
		const theme = await zip.file('ppt/theme/theme1.xml')!.async('string');
		const dark = theme.replace(/<a:lt1>.*?<\/a:lt1>/su, '<a:lt1><a:srgbClr val="101010"/></a:lt1>');
		expect(dark).not.toBe(theme);
		zip.file('ppt/theme/theme1.xml', dark);
		const loaded = await new PptxHandler().load(await zip.generateAsync({ type: 'arraybuffer' }));
		expect(loaded.notesMaster?.backgroundColor?.toUpperCase()).toBe('#FFFFFF');
		expect(loaded.slideMasters?.[0]).toBeDefined();
	});
});
