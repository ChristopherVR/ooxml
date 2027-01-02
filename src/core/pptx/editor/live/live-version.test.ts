/** A newer version of the open file, shown in an editor that has edits, undo steps and pictures. */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { parseRelationships, resolvePartPath } from '../../../opc/relationships';
import { mergePptxSnapshots } from '../../merge-snapshots';
import { createPresentationFromOutline } from '../../core/utils/suite-text';
import { cloneSlide, cloneTemplateElementsBySlideId } from '../render/clone';
import {
	buildSaveSlides,
	partitionTemplateElements,
	type TemplateElementMap,
} from '../render/template-editing';
import { readVersion } from './read-version';

const FIXTURES = path.resolve(__dirname, '../../__tests__/fixtures');
const RED =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const GREY =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';

interface State {
	slides: PptxSlide[];
	templates: TemplateElementMap;
}
const copy = ({ slides, templates }: State): State => ({
	slides: slides.map(cloneSlide),
	templates: cloneTemplateElementsBySlideId(templates),
});

/** What a binding does: immutable slides, a stack of copies, and saves of both. */
class Editor {
	past: State[] = [];
	future: State[] = [];
	private constructor(
		public handler: PptxHandler,
		public state: State,
		public stored: Uint8Array,
	) {}

	static async open(bytes: Uint8Array): Promise<Editor> {
		const handler = new PptxHandler();
		const { slides } = await handler.load(bytes.slice().buffer);
		const partition = partitionTemplateElements(slides);
		return new Editor(
			handler,
			{ slides: partition.slides, templates: partition.templateElementsBySlideId },
			bytes,
		);
	}

	get slides(): PptxSlide[] {
		return this.state.slides;
	}
	edit(change: (slides: PptxSlide[]) => PptxSlide[]): void {
		this.past.push(copy(this.state));
		this.future = [];
		this.state = { ...this.state, slides: change(this.state.slides) };
	}
	editShape(slide: number, id: string, patch: object | null): void {
		this.edit((slides) =>
			slides.map((item, index) =>
				index !== slide
					? item
					: {
							...item,
							elements: item.elements.flatMap((element) =>
								element.id !== id
									? element
									: patch
										? ({ ...element, ...patch } as PptxElement)
										: [],
							),
						},
			),
		);
	}
	undo(): void {
		this.future.push(copy(this.state));
		this.state = copy(this.past.pop()!);
	}
	redo(): void {
		this.past.push(copy(this.state));
		this.state = copy(this.future.pop()!);
	}
	save(): Promise<Uint8Array> {
		return this.handler.save(buildSaveSlides(this.slides, this.state.templates));
	}
	async store(): Promise<void> {
		this.stored = await this.save();
	}

	/** Shows what somebody else stored, combined with the edits made here. */
	async receive(remote: Uint8Array): Promise<void> {
		const saved = await this.save();
		const merged = await mergePptxSnapshots(this.stored, saved, remote);
		if (merged.status !== 'merged') throw new Error(merged.issues.join('\n'));
		await this.show(merged.bytes, saved);
		this.stored = remote;
	}
	async show(bytes: Uint8Array, saved?: Uint8Array): Promise<void> {
		const version = await readVersion({
			handler: this.handler,
			open: this.state,
			before: saved ?? (await this.save()),
			bytes,
			steps: [...this.past, ...this.future],
			load: {},
			resolve: async (_handler, slides) => slides,
		});
		const step = (state: State): State => ({
			slides: version.rewrite.slides(state.slides, true),
			templates: version.rewrite.templates(state.templates, true),
		});
		this.past = this.past.map(step);
		this.future = this.future.map(step);
		this.state = { ...version.shown };
		version.install();
		this.handler.dispose();
		this.handler = version.handler;
	}
}

const shapeText = (element: PptxElement | undefined): string | undefined =>
	(element as { text?: string } | undefined)?.text;
const texts = (slides: readonly PptxSlide[]) =>
	slides.map(({ elements }) => elements.map((element) => shapeText(element)));
const withText = (element: PptxElement, text: string): object => ({
	text,
	textSegments: [{ ...(element as { textSegments?: { text: string }[] }).textSegments?.[0], text }],
});
const textBox = (id: string, text: string, x = 100): PptxElement =>
	({
		id,
		type: 'text',
		x,
		y: 300,
		width: 200,
		height: 40,
		text,
		textSegments: [{ text, style: {} }],
	}) as PptxElement;
const picture = (id: string, data: string): PptxElement =>
	({
		id,
		type: 'picture',
		x: 10,
		y: 10,
		width: 50,
		height: 50,
		imageData: `data:image/png;base64,${data}`,
	}) as PptxElement;

/** The slides as another reader finds them. */
async function reopened(bytes: Uint8Array): Promise<PptxSlide[]> {
	return (await Editor.open(bytes)).slides;
}
/** The bytes of the pictures of a slide, by relationship. */
async function mediaOf(bytes: Uint8Array): Promise<string[]> {
	const zip = await JSZip.loadAsync(bytes);
	const media = Object.keys(zip.files).filter((name) => /^ppt\/media\//u.test(name));
	return Promise.all(media.map((name) => zip.file(name)!.async('base64')));
}

/** Every relationship of the package leads to a part. */
async function expectWhole(bytes: Uint8Array): Promise<void> {
	const zip = await JSZip.loadAsync(bytes);
	for (const name of Object.keys(zip.files)) {
		if (!/^ppt\/slides\/_rels\/.*\.rels$/u.test(name)) continue;
		const part = name.replace('_rels/', '').replace(/\.rels$/u, '');
		const rels = parseRelationships(await zip.file(name)!.async('string'));
		for (const { mode, target } of rels.values())
			if (mode !== 'External')
				expect(zip.file(resolvePartPath(part, target)), target).not.toBeNull();
		for (const [, id] of (await zip.file(part)!.async('string')).matchAll(
			/\sr:[a-z]+="([^"]+)"/giu,
		))
			expect(rels.has(id!), `${part} names ${id}`).toBe(true);
	}
}

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(
		await createPresentationFromOutline([
			{ title: 'One', bullets: ['First point'] },
			{ title: 'Two', bullets: ['Second point'] },
			{ title: 'Three', bullets: ['Third point'] },
		]),
	);
	// Only the title and the list, so that the tests can count shapes.
	for (const file of zip.file(/^ppt\/slides\/slide\d\.xml$/u)) {
		const xml = await file.async('string');
		zip.file(
			file.name,
			xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*type="sldNum"[\s\S]*?<\/p:sp>/u, ''),
		);
	}
	return zip.generateAsync({ type: 'uint8array' });
}

/** Somebody else: opens what is stored, changes it and stores it. */
async function remotely(bytes: Uint8Array, change: (other: Editor) => void): Promise<Uint8Array> {
	const other = await Editor.open(bytes);
	change(other);
	return other.save();
}

/** The deck as an application writes that numbers its parts and relationships anew. */
async function renumbered(bytes: Uint8Array): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const swap = (text: string) =>
		text
			.replaceAll('slides/slide1.xml', 'slides/slideX.xml')
			.replaceAll('slides/slide3.xml', 'slides/slide1.xml')
			.replaceAll('slides/slideX.xml', 'slides/slide3.xml');
	const parts = ['ppt/slides/slide1.xml', 'ppt/slides/slide3.xml'];
	const names = parts.flatMap((part) => [part, part.replace('slides/', 'slides/_rels/') + '.rels']);
	const texts = await Promise.all(names.map((name) => zip.file(name)!.async('string')));
	for (const [index, name] of names.entries()) zip.file(name, texts[(index + 2) % 4]!);
	for (const name of ['[Content_Types].xml', 'ppt/_rels/presentation.xml.rels'])
		zip.file(name, swap(await zip.file(name)!.async('string')));
	return zip.generateAsync({ type: 'uint8array' });
}

const title = (editor: Editor, slide = 0) => editor.slides[slide]!.elements[0]!;
const setText = (editor: Editor, slide: number, text: string) =>
	editor.editShape(slide, title(editor, slide).id, withText(title(editor, slide), text));
const addTo = (editor: Editor, slide: number, element: PptxElement) =>
	editor.edit((slides) =>
		slides.map((item, index) =>
			index === slide ? { ...item, elements: [...item.elements, element] } : item,
		),
	);

describe('showing a newer version of the open file', () => {
	it('shows what others changed and leaves everything else the same objects', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		const before = editor.slides.map((slide) => ({ slide, elements: [...slide.elements] }));
		await editor.receive(await remotely(stored, (other) => setText(other, 1, 'Second, edited')));
		expect(shapeText(title(editor, 1))).toBe('Second, edited');
		expect(title(editor, 1).id).toBe(before[1]!.elements[0]!.id);
		expect(editor.slides[1]!.elements[1]).toBe(before[1]!.elements[1]);
		expect(editor.slides[0]).toBe(before[0]!.slide);
		expect(editor.slides[2]).toBe(before[2]!.slide);
	});

	it('keeps unsaved edits, and a save has both', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		editor.editShape(0, title(editor).id, { x: 300 });
		addTo(editor, 0, textBox('mine', 'Mine'));
		const remote = await remotely(stored, (other) => {
			setText(other, 0, 'Theirs');
			addTo(other, 2, textBox('theirs', 'New'));
		});
		await editor.receive(remote);
		for (const slides of [editor.slides, await reopened(await editor.save())]) {
			expect(texts(slides)).toStrictEqual([
				['Theirs', '• First point', 'Mine'],
				['Two', '• Second point'],
				['Three', '• Third point', 'New'],
			]);
			expect(slides[0]!.elements[0]!.x).toBeCloseTo(300);
		}
		expect(editor.slides[0]!.elements[2]!.id).toBe('mine');
	});

	it('keeps what a slide says of a layout that is in the shared session and not in the file', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		const layoutPath = 'room-layout:x1:ppt/slideLayouts/slideLayout9.xml';
		editor.edit((slides) => slides.map((slide) => ({ ...slide, layoutPath })));
		setText(editor, 2, 'Mine');

		await editor.receive(await remotely(stored, (other) => setText(other, 1, 'Theirs')));

		const all = [layoutPath, layoutPath, layoutPath];
		expect(editor.slides.map((slide) => slide.layoutPath)).toStrictEqual(all);
		expect(texts(editor.slides).map(([first]) => first)).toStrictEqual(['One', 'Theirs', 'Mine']);
		editor.undo();
		expect(editor.slides.map((slide) => slide.layoutPath)).toStrictEqual(all);
	});

	it('undoes and redoes only what this person did', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		const x = title(editor).x;
		editor.editShape(0, title(editor).id, { x: 300 });
		addTo(editor, 0, textBox('mine', 'Mine'));
		await editor.receive(
			await remotely(stored, (other) => {
				setText(other, 0, 'Theirs');
				setText(other, 1, 'Theirs too');
			}),
		);
		editor.undo();
		expect(texts(editor.slides)[0]).toStrictEqual(['Theirs', '• First point']);
		expect(title(editor).x).toBeCloseTo(300);
		editor.undo();
		expect(title(editor).x).toBeCloseTo(x);
		expect(texts(editor.slides).map(([first]) => first)).toStrictEqual([
			'Theirs',
			'Theirs too',
			'Three',
		]);
		const undone = await reopened(await editor.save());
		expect(undone[0]!.elements[0]!.x).toBeCloseTo(x);
		expect(texts(undone)[0]).toStrictEqual(['Theirs', '• First point']);
		editor.redo();
		editor.redo();
		expect(texts(editor.slides)[0]).toStrictEqual(['Theirs', '• First point', 'Mine']);
		expect(title(editor).x).toBeCloseTo(300);
	});

	it('does not take back what others wrote in a place that was edited here before', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		setText(editor, 0, 'One of mine');
		editor.editShape(0, title(editor).id, { x: 300 });
		await editor.store();
		await editor.receive(
			await remotely(editor.stored, (other) => {
				setText(other, 0, 'One of mine and theirs');
				other.editShape(0, title(other).id, { x: 500 });
			}),
		);
		editor.undo();
		expect(title(editor).x).toBeCloseTo(500);
		editor.undo();
		expect(shapeText(title(editor))).toBe('One and theirs');
	});

	it('leaves a shape that others changed when its insertion is undone', async () => {
		const editor = await Editor.open(await deck());
		addTo(editor, 0, textBox('mine', 'Mine'));
		await editor.store();
		await editor.receive(
			await remotely(editor.stored, (other) => {
				const box = other.slides[0]!.elements[2]!;
				other.editShape(0, box.id, withText(box, 'Mine, edited by them'));
			}),
		);
		editor.undo();
		expect(texts(editor.slides)[0]).toContain('Mine, edited by them');
	});

	it('takes shapes away that others deleted, also from undo steps', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		editor.editShape(1, editor.slides[1]!.elements[0]!.id, { x: 300 });
		await editor.receive(
			await remotely(stored, (other) => other.editShape(0, other.slides[0]!.elements[1]!.id, null)),
		);
		expect(texts(editor.slides)[0]).toStrictEqual(['One']);
		editor.undo();
		expect(texts(editor.slides)[0]).toStrictEqual(['One']);
	});

	it('brings a deleted picture back from a package that is gone', async () => {
		const first = await Editor.open(await deck());
		addTo(first, 0, picture('red', RED));
		const editor = await Editor.open(await first.save());
		editor.editShape(0, editor.slides[0]!.elements[2]!.id, null);
		await editor.store();
		expect(await mediaOf(editor.stored)).not.toContain(RED);
		// Theirs gets the name of the part that the deleted picture had.
		await editor.receive(
			await remotely(editor.stored, (other) => addTo(other, 1, picture('grey', GREY))),
		);
		editor.undo();
		expect(editor.slides[0]!.elements).toHaveLength(3);
		const saved = await editor.save();
		expect((await mediaOf(saved)).sort()).toStrictEqual([RED, GREY].sort());
		const zip = await JSZip.loadAsync(saved);
		const target = async (slide: number) => {
			const rels = await zip.file(`ppt/slides/_rels/slide${slide}.xml.rels`)!.async('string');
			const name = /media\/[^"]+/u.exec(rels)![0];
			return zip.file(`ppt/${name}`)!.async('base64');
		};
		expect(await target(1)).toBe(RED);
		expect(await target(2)).toBe(GREY);
	});

	it('follows slides that were added, moved and removed, and keeps their ids', async () => {
		const stored = await deck();
		const editor = await Editor.open(stored);
		const ids = editor.slides.map(({ id }) => id);
		setText(editor, 1, 'Two, mine');
		await editor.receive(
			await remotely(stored, (other) =>
				other.edit(([one, two, three]) => [
					three!,
					{ id: 'fresh', rId: '', slideNumber: 2, elements: [textBox('b', 'Fresh')] } as PptxSlide,
					one!,
					two!,
				]),
			),
		);
		expect(texts(editor.slides).map(([first]) => first)).toStrictEqual([
			'Three',
			'Fresh',
			'One',
			'Two, mine',
		]);
		expect(editor.slides.map(({ id }) => id).filter((id) => ids.includes(id))).toStrictEqual([
			ids[2],
			ids[0],
			ids[1],
		]);
		editor.undo();
		expect(texts(editor.slides).map(([first]) => first)).toStrictEqual([
			'Three',
			'Fresh',
			'One',
			'Two',
		]);
		setText(editor, 2, 'One, edited');
		expect(texts(await reopened(await editor.save())).map(([first]) => first)).toStrictEqual([
			'Three',
			'Fresh',
			'One, edited',
			'Two',
		]);
	});

	it('brings a deleted slide back', async () => {
		const first = await Editor.open(await deck());
		addTo(first, 1, picture('red', RED));
		const editor = await Editor.open(await first.save());
		editor.edit((slides) => slides.filter((_slide, index) => index !== 1));
		await editor.store();
		await editor.receive(await remotely(editor.stored, (other) => setText(other, 0, 'Theirs')));
		editor.undo();
		const saved = await editor.save();
		for (const slides of [editor.slides, await reopened(saved)])
			expect(texts(slides)).toStrictEqual([
				['Theirs', '• First point'],
				['Two', '• Second point', undefined],
				['Three', '• Third point'],
			]);
		expect(await mediaOf(saved)).toStrictEqual([RED]);
	});

	it('knows the slides of an application that names its parts anew', async () => {
		const first = await Editor.open(await deck());
		addTo(first, 0, picture('red', RED));
		addTo(first, 2, picture('grey', GREY));
		const stored = await first.save();
		const editor = await Editor.open(stored);
		const before = editor.slides;
		setText(editor, 0, 'One, mine');
		const saved = await editor.save();
		await editor.show(await renumbered(saved), saved);
		expect(editor.slides.map(({ id }) => id)).toStrictEqual(before.map(({ id }) => id));
		setText(editor, 2, 'Three, later');
		editor.undo();
		editor.undo();
		editor.redo();
		editor.redo();
		const bytes = await editor.save();
		expect(texts(await reopened(bytes)).map(([text]) => text)).toStrictEqual([
			'One, mine',
			'Two',
			'Three, later',
		]);
		const zip = await JSZip.loadAsync(bytes);
		const picturesOf = async (slide: number) => {
			const rels = await zip.file(`ppt/slides/_rels/slide${slide}.xml.rels`)!.async('string');
			return zip.file(`ppt/${/media\/[^"]+/u.exec(rels)![0]}`)!.async('base64');
		};
		expect(await picturesOf(3)).toBe(RED);
		expect(await picturesOf(1)).toBe(GREY);
	});

	it('writes no slide again that nobody changed since', async () => {
		const stored = readFileSync(path.join(FIXTURES, 'e2e/canvas-interaction.pptx'));
		const editor = await Editor.open(new Uint8Array(stored));
		const saved = await editor.save();
		await editor.show(saved, saved);
		const [a, b] = await Promise.all([saved, await editor.save()].map((x) => JSZip.loadAsync(x)));
		const part = 'ppt/slides/slide1.xml';
		expect(await b!.file(part)!.async('string')).toBe(await a!.file(part)!.async('string'));
	});

	it.each(['chart', 'smartArt', 'table'] as const)(
		'brings a deleted %s back whole',
		async (type) => {
			const stored = new Uint8Array(
				readFileSync(path.join(FIXTURES, 'corpus/smartart-chart-table-mix.pptx')),
			);
			const editor = await Editor.open(stored);
			const slide = editor.slides.findIndex(({ elements }) =>
				elements.some((element) => element.type === type),
			);
			const element = editor.slides[slide]!.elements.find((item) => item.type === type)!;
			editor.editShape(slide, element.id, null);
			await editor.store();
			await editor.receive(
				await remotely(editor.stored, (other) => addTo(other, slide, textBox('t', 'Theirs'))),
			);
			editor.undo();
			const saved = await editor.save();
			const again = (await reopened(saved))[slide]!;
			expect(texts([again])[0]).toContain('Theirs');
			const back = again.elements.find((item) => item.type === type)!;
			const content = (item: PptxElement) =>
				item.type === 'chart'
					? item.chartData?.series.map(({ name, values }) => ({ name, values }))
					: item.type === 'smartArt'
						? item.smartArtData?.nodes.map(({ text }) => text)
						: item.type === 'table'
							? item.tableData?.rows.map(({ cells }) => cells.map(({ text }) => text))
							: undefined;
			expect(content(back)).toBeDefined();
			expect(content(back)).toStrictEqual(content(element));
			await expectWhole(saved);
		},
	);

	it('goes on with one version after the other', async () => {
		const editor = await Editor.open(
			new Uint8Array(readFileSync(path.join(FIXTURES, 'corpus/smartart-chart-table-mix.pptx'))),
		);
		addTo(editor, 0, picture('mine', RED));
		for (const round of [1, 2, 3]) {
			await editor.store();
			await editor.receive(
				await remotely(editor.stored, (other) =>
					addTo(other, 0, textBox(`t${round}`, `Theirs ${round}`)),
				),
			);
			addTo(editor, 0, textBox(`m${round}`, `Mine ${round}`));
		}
		const saved = await editor.save();
		await expectWhole(saved);
		expect((await mediaOf(saved)).filter((data) => data === RED)).toHaveLength(1);
		const found = texts(await reopened(saved))[0]!.filter((text) =>
			/^(?:Mine|Theirs)/u.test(text!),
		);
		expect(found.sort()).toStrictEqual(
			['Mine 1', 'Mine 2', 'Mine 3', 'Theirs 1', 'Theirs 2', 'Theirs 3'].sort(),
		);
		for (const _step of [1, 2, 3, 4]) editor.undo();
		expect(
			texts(await reopened(await editor.save()))[0]!.filter((text) =>
				/^(?:Mine|Theirs)/u.test(text!),
			),
		).toStrictEqual(['Theirs 1', 'Theirs 2', 'Theirs 3']);
	});

	/** A second deck reading of the first, with the notes the slides have in the file. */
	const notesOf = async (bytes: Uint8Array) =>
		(await reopened(bytes)).map(({ notes }) => notes ?? '');
	const setNotes = (editor: Editor, slide: number, notes: string) =>
		editor.edit((slides) =>
			slides.map((item, index) =>
				index === slide ? { ...item, notes, notesSegments: [{ text: notes, style: {} }] } : item,
			),
		);

	it('takes the first notes of a slide out of the file when they are undone', async () => {
		const editor = await Editor.open(await deck());
		setNotes(editor, 0, 'Not for you');
		await editor.store();
		expect(await notesOf(editor.stored)).toStrictEqual(['Not for you', '', '']);
		editor.undo();
		await editor.store();
		expect(await notesOf(editor.stored)).toStrictEqual(['', '', '']);
		editor.redo();
		await editor.store();
		expect(await notesOf(editor.stored)).toStrictEqual(['Not for you', '', '']);
		// The same once a version of others came in between, with a handler that only read them.
		await editor.receive(await remotely(editor.stored, (other) => setText(other, 1, 'Theirs')));
		editor.undo();
		const saved = await editor.save();
		expect(await notesOf(saved)).toStrictEqual(['', '', '']);
		const zip = await JSZip.loadAsync(saved);
		for (const name of Object.keys(zip.files).filter((part) => /notesSlide\d/u.test(part)))
			expect(await zip.file(name)?.async('string')).not.toContain('Not for you');
	});

	it('keeps the notes of others when notes made here are undone', async () => {
		const editor = await Editor.open(await deck());
		setNotes(editor, 0, 'Mine');
		await editor.receive(
			await remotely(editor.stored, (other) => {
				setNotes(other, 1, 'Theirs');
				setNotes(other, 2, 'Theirs, too');
			}),
		);
		editor.undo();
		expect(await notesOf(await editor.save())).toStrictEqual(['', 'Theirs', 'Theirs, too']);
	});

	it('takes an added slide out again after others put one before it', async () => {
		const editor = await Editor.open(await deck());
		editor.edit((slides) => [
			...slides,
			{ id: 'mine', rId: '', slideNumber: 4, elements: [textBox('box', 'Mine')] } as PptxSlide,
		]);
		await editor.store();
		await editor.receive(
			await remotely(editor.stored, (other) =>
				other.edit((slides) => [
					{
						id: 'theirs',
						rId: '',
						slideNumber: 1,
						elements: [textBox('b', 'Theirs')],
					} as PptxSlide,
					...slides,
				]),
			),
		);
		const firsts = () => texts(editor.slides).map(([first]) => first);
		expect(firsts()).toStrictEqual(['Theirs', 'One', 'Two', 'Three', 'Mine']);
		editor.undo();
		expect(firsts()).toStrictEqual(['Theirs', 'One', 'Two', 'Three']);
		expect(texts(await reopened(await editor.save()))).toHaveLength(4);
		editor.redo();
		expect(firsts()).toStrictEqual(['Theirs', 'One', 'Two', 'Three', 'Mine']);
		await editor.receive(
			await remotely(await editor.save(), (other) => setText(other, 4, 'Mine and theirs')),
		);
		// They worked on it: now it stays.
		editor.undo();
		expect(firsts()).toStrictEqual(['Theirs', 'One', 'Two', 'Three', 'Mine and theirs']);
	});

	it('undoes the other shapes of a slide on which others changed one', async () => {
		const editor = await Editor.open(await deck());
		const x = title(editor).x;
		editor.editShape(0, title(editor).id, { x: 300 });
		addTo(editor, 0, textBox('mine', 'Mine'));
		addTo(editor, 0, textBox('other', 'Other', 400));
		await editor.store();
		await editor.receive(
			await remotely(editor.stored, (other) => {
				const box = other.slides[0]!.elements[2]!;
				other.editShape(0, box.id, withText(box, 'Mine, edited by them'));
			}),
		);
		const shown = () => texts(editor.slides)[0];
		editor.undo();
		expect(shown()).toStrictEqual(['One', '• First point', 'Mine, edited by them']);
		editor.undo();
		expect(shown()).toStrictEqual(['One', '• First point', 'Mine, edited by them']);
		expect(title(editor).x).toBeCloseTo(300);
		editor.undo();
		expect(shown()).toStrictEqual(['One', '• First point', 'Mine, edited by them']);
		expect(title(editor).x).toBeCloseTo(x);
		const again = await reopened(await editor.save());
		expect(texts(again)[0]).toStrictEqual(shown());
		expect(again[0]!.elements[0]!.x).toBeCloseTo(x);
		for (const _step of [1, 2, 3]) editor.redo();
		expect(shown()).toStrictEqual(['One', '• First point', 'Mine, edited by them', 'Other']);
		expect(title(editor).x).toBeCloseTo(300);
	});

	it.each([
		['picture', { type: 'image', imageData: `data:image/png;base64,${RED}` }],
		[
			'shape filled with a picture',
			{
				type: 'shape',
				shapeType: 'rect',
				shapeStyle: { fillMode: 'image', fillImageUrl: `data:image/png;base64,${RED}` },
			},
		],
		['shape', { type: 'shape', shapeType: 'ellipse' }],
		['connector', { type: 'connector', shapeType: 'line' }],
		[
			'drawing',
			{
				type: 'ink',
				inkPaths: ['M0 0 L10 10'],
				inkColors: ['#ff0000'],
				inkWidths: [2],
				inkOpacities: [1],
				inkTool: 'pen',
			},
		],
		[
			'group',
			{
				type: 'group',
				children: [{ ...picture('inner', RED), type: 'image' }, textBox('words', 'Words')],
			},
		],
	])('knows an inserted %s again in the next version', async (_name, element) => {
		const editor = await Editor.open(await deck());
		const frame = { x: 10, y: 10, width: 90, height: 80 };
		addTo(editor, 0, { id: 'mine', ...frame, ...element } as unknown as PptxElement);
		await editor.store();
		await editor.receive(
			await remotely(editor.stored, (other) =>
				other.edit((slides) =>
					slides.map((slide, index) =>
						index === 0
							? {
									...slide,
									elements: [
										textBox('theirs', 'Theirs'),
										...slide.elements.map((shape, at) => (at === 2 ? { ...shape, y: 60 } : shape)),
									],
								}
							: slide,
					),
				),
			),
		);
		const own = editor.slides[0]!.elements.find(({ id }) => id === 'mine')!;
		expect(own?.y).toBeCloseTo(60);
		expect(editor.slides[0]!.elements).toHaveLength(4);
		if (own.type === 'group')
			expect(own.children.map(({ id }) => id)).toStrictEqual(['inner', 'words']);
		editor.editShape(0, 'mine', { x: 200 });
		editor.undo();
		// Others worked on it, so taking it in is not undone.
		editor.undo();
		editor.redo();
		editor.redo();
		expect(editor.slides[0]!.elements).toHaveLength(4);
		expect(editor.slides[0]!.elements.find(({ id }) => id === 'mine')).toMatchObject({ x: 200 });
		const saved = await editor.save();
		await expectWhole(saved);
		expect((await reopened(saved))[0]!.elements).toHaveLength(4);
	});
});
