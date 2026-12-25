import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { SnapshotMergeResult } from '../../opc/merge-snapshots';
import {
	auditPackage,
	editFile,
	named,
	repositoryFile,
	seededRandom,
	type EditedFile,
} from '../../test-support/merge-files';
import type { MergeOverlap, MergeSide } from '../../text/merge-overlap';
import { NS } from '../../xml/namespaces';
import { elements, parseXml } from '../../xml/xml';
import { PptxHandler } from '../core/PptxHandler';
import { mergePptxSnapshots } from '../merge-snapshots';

const P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const SHOW = 'ppt/presentation.xml';
const FIRST = 256;

/** A show such as `Intro 1 2 | Body 3 4`; `order` is the show, where the sections do not say it. */
async function deck(sections: string | undefined, order?: string): Promise<Uint8Array> {
	const own = (sections ?? '')
		.split('|')
		.map((section) => section.trim().split(/\s+/u))
		.map(([name = '', ...slides]) => ({ name, slides }));
	const show = order?.split(' ') ?? own.flatMap(({ slides }) => slides);
	const id = (slide: string) => FIRST + Number(slide);
	const list = own
		.map(
			({ name, slides }) =>
				`<p14:section name="${name.replace(/=.*/u, '')}" id="{${name.replace(/.*=/u, '')}}"><p14:sldIdLst>${slides.map((slide) => `<p14:sldId id="${id(slide)}"/>`).join('')}</p14:sldIdLst></p14:section>`,
		)
		.join('');
	const zip = new JSZip();
	const types = show.map(
		(slide) =>
			`<Override PartName="/ppt/slides/slide${slide}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
	);
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${NS.contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${types.join('')}</Types>`,
	);
	const rel = (key: string, type: string, target: string) =>
		`<Relationship Id="${key}" Type="${NS.r}/${type}" Target="${target}"/>`;
	const rels = (content: string) => `<Relationships xmlns="${NS.rels}">${content}</Relationships>`;
	zip.file('_rels/.rels', rels(rel('rId1', 'officeDocument', SHOW)));
	zip.file(
		SHOW,
		`<p:presentation xmlns:p="${NS.p}" xmlns:r="${NS.r}"><p:sldIdLst>${show.map((slide) => `<p:sldId id="${id(slide)}" r:id="rId${slide}"/>`).join('')}</p:sldIdLst>${sections === undefined ? '' : `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="${P14}">${list}</p14:sectionLst></p:ext></p:extLst>`}</p:presentation>`,
	);
	zip.file(
		'ppt/_rels/presentation.xml.rels',
		rels(show.map((slide) => rel(`rId${slide}`, 'slide', `slides/slide${slide}.xml`)).join('')),
	);
	for (const slide of show)
		zip.file(
			`ppt/slides/slide${slide}.xml`,
			`<p:sld xmlns:p="${NS.p}" xmlns:a="${NS.a}"><p:cSld name="${slide}"><p:spTree/></p:cSld></p:sld>`,
		);
	return zip.generateAsync({ type: 'uint8array' });
}
/** The sections of a file as `deck` takes them; fails where they do not match the show. */
async function sectionsOf(bytes: Uint8Array): Promise<string> {
	const zip = await JSZip.loadAsync(bytes);
	const root = parseXml(await zip.file(SHOW)!.async('string')).documentElement;
	const slides = (parent: Element) =>
		elements(elements(parent).find(({ localName }) => localName === 'sldIdLst')!).map((own) =>
			String(Number(own.getAttribute('id')) - FIRST),
		);
	const show = slides(root);
	const sections = named(root, 'section');
	if (!sections.length) return show.join(' ');
	expect(sections.flatMap(slides)).toEqual(show);
	return sections
		.map((section) => [section.getAttribute('name'), ...slides(section)].join(' '))
		.join(' | ');
}
type Shows = readonly (string | undefined | readonly [string | undefined, string])[];
const open = (shows: Shows) =>
	Promise.all(
		shows.map((show) =>
			typeof show === 'object' ? deck(...(show as [string | undefined, string])) : deck(show),
		),
	) as unknown as Promise<[Uint8Array, Uint8Array, Uint8Array]>;
const bytesOf = (result: SnapshotMergeResult) => {
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	return result.bytes;
};
/** The text of every part of a file. */
async function partsOf(bytes: Uint8Array): Promise<string[][]> {
	const zip = await JSZip.loadAsync(bytes);
	return Promise.all(
		Object.values(zip.files).map(async (file) => [file.name, await file.async('string')]),
	);
}
/** The overlaps of a merge, and what taking one version at all of them gives. */
async function ask(shows: Shows, side: MergeSide) {
	const files = await open(shows);
	const first = await mergePptxSnapshots(...files);
	const where: string[] = [];
	const choices: Record<string, MergeSide> = {};
	let result = first;
	for (let round = 0; round < 4 && result.status === 'unresolved'; round++) {
		for (const overlap of result.overlaps!) {
			if (!Object.hasOwn(choices, overlap.id)) where.push(overlap.where);
			choices[overlap.id] = side;
		}
		result = await mergePptxSnapshots(...files, { choices });
	}
	return { first, where, sections: await sectionsOf(bytesOf(result)) };
}

const BASE = 'Intro 1 2 | Body 3 4';

describe('sections of a merged presentation', () => {
	describe.each([
		[
			'two slides past one border in opposite directions',
			'Intro 1 | Body 2 3 4',
			'Intro 1 2 3 | Body 4',
		],
		[
			'a slide past the border and another one before it',
			'Intro 1 | Body 2 3 4',
			['Intro 2 1 | Body 3 4'],
		],
		['one slide to two sections', 'Intro 1 | Body 2 3 4', 'Intro 1 | New 2 | Body 3 4'],
		[
			'a slide into a section of its own with the next one',
			'Intro 1 | New 2 | Body 3 4',
			'Intro 1 2 3 | Body 4',
		],
		[
			'a slide after one that goes to the next section',
			'Intro 1 2 5 | Body 3 4',
			'Intro 1 | Body 2 3 4',
		],
		[
			'a slide before one that goes to the section before it',
			'Intro 1 2 | Body 5 3 4',
			'Intro 1 2 3 | Body 4',
		],
		['a section, and a slide into it', 'Body 3 4 | Intro 1 2', 'Intro 1 | Body 2 3 4'],
	] as const)('asks when the versions move or add %s', (_name, ...own) => {
		const [mine, theirs] = own.map(String) as [string, string];
		it.each(['mine', 'theirs'] as const)('and takes %s whole', async (side) => {
			for (const [local, remote] of [
				[mine, theirs],
				[theirs, mine],
			] as const) {
				const { first, where, sections } = await ask([BASE, local, remote], side);
				expect(first.status).toBe('unresolved');
				expect(
					where.every((place) => /^(?:Section|Slide)/u.test(place)),
					where.join(),
				).toBe(true);
				const chosen = side === 'mine' ? local : remote;
				// A new slide of the other version stays, in the section where it is now.
				const without = chosen.includes('5') ? sections : sections.replace(/ 5/u, '');
				expect(without).toBe(chosen);
			}
		});
	});

	it('names the sections and shows the slides of each', async () => {
		const files = await open([BASE, 'Intro 1 | Body 2 3 4', 'Intro 1 2 3 | Body 4']);
		expect(await mergePptxSnapshots(...files)).toMatchObject({
			status: 'unresolved',
			overlaps: [
				{
					kind: 'edited',
					where: 'Section Intro, section Body',
					base: { text: 'Intro: 1-2\nBody: 3-4' },
					mine: { text: 'Intro: 1\nBody: 2-4' },
					theirs: { text: 'Intro: 1-3\nBody: 4' },
				},
			],
		});
	});

	it.each([
		[
			'moves over different borders',
			'Intro 1 2 | Body 3 4 | End 5 6',
			'Intro 1 | Body 2 3 4 | End 5 6',
			'Intro 1 2 | Body 3 4 5 | End 6',
			'Intro 1 | Body 2 3 4 5 | End 6',
		],
		['the same move', BASE, 'Intro 1 | Body 2 3 4', 'Intro 1 | Body 2 3 4', 'Intro 1 | Body 2 3 4'],
		[
			'a moved slide and a renamed section',
			BASE,
			'Intro 1 | Body 2 3 4',
			'Start=Intro 1 2 | Body 3 4',
			'Start 1 | Body 2 3 4',
		],
		[
			'a moved slide and one that is deleted',
			BASE,
			'Intro 1 | Body 2 3 4',
			'Intro 1 2 | Body 4',
			'Intro 1 | Body 2 4',
		],
		[
			'a move to the end of the next section',
			BASE,
			'Intro 1 | Body 3 4 2',
			'Intro 1 2 3 | Body 4',
			'Intro 1 3 | Body 4 2',
		],
		[
			'new slides on both sides of a border',
			BASE,
			'Intro 1 2 | Body 8 3 4',
			'Intro 1 2 9 | Body 3 4',
			'Intro 1 2 9 | Body 8 3 4',
		],
		[
			'new sections beside one another',
			BASE,
			'Intro 1 | Z 2 | Body 3 4',
			'Intro 1 2 | A 3 | Body 4',
			'Intro 1 | Z 2 | A 3 | Body 4',
		],
		[
			'a new section and a slide in the next one',
			BASE,
			'Intro 1 | Z 2 | Body 3 4',
			'Intro 1 2 | Body 3 4 9',
			'Intro 1 | Z 2 | Body 3 4 9',
		],
		[
			'sections in a deck without any, and a new slide',
			undefined,
			'Intro 1 | Body 2 3',
			undefined,
			'Intro 1 | Body 2 9 3',
		],
	] as const)('combines %s without a question', async (_name, base, mine, theirs, expected) => {
		const plain = (show: string | undefined, order: string) =>
			show === undefined ? ([undefined, order] as const) : show;
		for (const isSwapped of [false, true]) {
			const own = [mine, plain(theirs, '1 2 9 3')];
			const files = await open([plain(base, '1 2 3'), ...(isSwapped ? own.reverse() : own)]);
			expect(await sectionsOf(bytesOf(await mergePptxSnapshots(...files)))).toBe(expected);
		}
	});

	it.each([
		[
			'an order of slides',
			'Intro 1 2 | Body 3 4 | End 5 6',
			'Intro 1 | Body 2 3 4 | End 5 6',
			'Intro 2 1 | Body 3 4 | End 6 5',
			'Section Intro, section Body',
			'Intro 1 | Body 2 3 4 | End 6 5',
			'Intro 2 1 | Body 3 4 | End 6 5',
		],
		[
			'an order of sections',
			'Intro 1 2 | Body 3 | C 5 6 | D 7',
			'Intro 1 | Body 2 3 | C 5 6 | D 7',
			'Intro 1 | New 2 | Body 3 | D 7 | C 5 6',
			'Section New, section Body',
			'Intro 1 | Body 2 3 | D 7 | C 5 6',
			'Intro 1 | New 2 | Body 3 | D 7 | C 5 6',
		],
		[
			'a slide in another section',
			'Intro 1 2 | Body 3 4 | C 5 6 | D 7',
			'Intro 1 | Body 2 3 4 | C 5 6 | D 7',
			'Intro 1 2 3 | Body 4 | C 5 | D 6 7',
			'Section Intro, section Body',
			'Intro 1 | Body 2 3 4 | C 5 | D 6 7',
			'Intro 1 2 3 | Body 4 | C 5 | D 6 7',
		],
	] as const)(
		'keeps %s that the question does not name',
		async (_name, base, one, other, place, first, second) => {
			// Where only one version has an order that the shows do not say by themselves.
			const files = [base, one, other].map((own) => [own, own.match(/\d+/gu)!.join(' ')] as const);
			for (const [shows, sides] of [
				[files, ['mine', 'theirs']],
				[
					[files[0]!, files[2]!, files[1]!],
					['theirs', 'mine'],
				],
			] as const)
				for (const [side, expected] of [
					[sides[0]!, first],
					[sides[1]!, second],
				] as const) {
					const { where, sections } = await ask(shows, side as MergeSide);
					expect(where).toEqual([place]);
					expect(sections).toBe(expected);
				}
		},
	);

	it('shows a slide that moved by the number it had', async () => {
		const files = await open([
			'Intro 1 2 | Body 3 4',
			'Intro 1 | Body 2 3 4',
			['Intro 2 1 | Body 3 4', '2 1 3 4'],
		]);
		const { overlaps } = (await mergePptxSnapshots(...files)) as { overlaps: MergeOverlap[] };
		expect(overlaps).toMatchObject([
			{
				mine: { text: 'Intro: 1\nBody: 2-4' },
				theirs: { text: 'Intro: 2, 1\nBody: 3-4' },
			},
		]);
	});

	it('puts a slide that a choice keeps back in its section', async () => {
		const base = await deck(BASE);
		const mine = await deck('Intro 1 2 | Body 4');
		const theirs = await editFile(base, (file) =>
			named(file.doc('ppt/slides/slide3.xml'), 'cSld')[0]!.setAttribute('name', 'edited'),
		);
		for (const [one, other, side] of [
			[mine, theirs, 'theirs'],
			[theirs, mine, 'mine'],
		] as const) {
			const first = await mergePptxSnapshots(base, one, other);
			const overlaps = first.status === 'unresolved' ? first.overlaps! : [];
			expect(overlaps.map(({ where }) => where)).toEqual(['Slide 3']);
			const choices = { [overlaps[0]!.id]: side };
			const result = await mergePptxSnapshots(base, one, other, { choices });
			expect(await sectionsOf(bytesOf(result))).toBe(BASE);
		}
	});

	it('takes no sections where the chosen version has none', async () => {
		const shows = [[undefined, '1 2 3'], 'Intro 1 | Body 2 3', [undefined, '2 1 3']] as const;
		expect((await ask(shows, 'theirs')).sections).toBe('2 1 3');
		expect((await ask([shows[0], shows[2], shows[1]], 'theirs')).sections).toBe(shows[1]);
	});

	it('does not ask about a file whose sections never matched its show', async () => {
		const shows = [
			['Intro 1 2 | Body 3 4', '4 1 2 3'],
			['Intro 1 2 | Body 3 4', '4 1 2 3 5'],
			['Intro 1 2 | Body 3 4', '4 6 1 2 3'],
		] as const;
		const result = await mergePptxSnapshots(...(await open(shows)));
		expect(await sectionsOf(bytesOf(result))).toBe('Intro 4 6 1 2 | Body 3 5');
	});

	it('gives a valid file for random moves, with every new slide and one side whole', async () => {
		const names = ['Intro', 'Body', 'More', 'End'];
		const random = seededRandom(4711);
		const pick = <T>(list: readonly T[]) => list[random(list.length)]!;
		let [asked, alone] = [0, 0];
		for (let round = 0; round < 60; round++) {
			const start = names.map((name, at) => [name, `${at * 2 + 1}`, `${at * 2 + 2}`]);
			const edit = (added: string) => {
				const own = start.map((section) => [...section]);
				for (let count = 1 + random(3); count; count--) {
					// Mostly over the border between two sections, which leaves the show as it is.
					const at = random(own.length - 1);
					const [left, right] = [own[at]!, own[at + 1]!];
					const move = random(6);
					if (move < 2 && left.length > 1) right.splice(1, 0, left.pop()!);
					else if (move < 4 && right.length > 1) left.push(...right.splice(1, 1));
					else if (move === 4 && left.length > 1)
						pick(own).push(...left.splice(1 + random(left.length - 1), 1));
					else if (!own.flat().includes(added)) left.splice(1 + random(left.length), 0, added);
				}
				return own.map((section) => section.join(' ')).join(' | ');
			};
			const shows = [start.map((own) => own.join(' ')).join(' | '), edit('21'), edit('22')];
			const files = await open(shows);
			const first = await mergePptxSnapshots(...files);
			const again = await mergePptxSnapshots(...files);
			// The bytes have the time of the merge.
			expect(again.status).toBe(first.status);
			if (first.status !== 'merged') expect(again).toEqual(first);
			else expect(await partsOf(bytesOf(again))).toEqual(await partsOf(first.bytes));
			if (first.status === 'merged') {
				const found = await sectionsOf(first.bytes);
				// Every slide is where the version that moved it has it.
				const place = (show: string, slide: string) =>
					show
						.split(' | ')
						.find((own) => own.split(' ').includes(slide))
						?.split(' ')[0];
				for (const slide of new Set(found.split(/\D+/u).filter(Boolean))) {
					const [was, left, right] = shows.map((show) => place(show, slide));
					expect(place(found, slide), `${shows.join('\n')}\n${found}`).toBe(
						left === was ? right : left,
					);
				}
				continue;
			}
			asked++;
			for (const side of ['mine', 'theirs'] as const) {
				const { sections, where } = await ask(shows, side);
				expect(where).not.toContain('Whole document');
				// A choice about the order of slides takes those of one version there.
				if (where.some((place) => !place.startsWith('Section'))) continue;
				for (const [at, slide] of ['21', '22'].entries())
					expect(sections.includes(slide)).toBe(shows[at + 1]!.includes(slide));
				alone++;
			}
		}
		expect(asked).toBeGreaterThan(5);
		expect(alone).toBeGreaterThan(5);
	});

	it('is read by the presentation reader as it was chosen, in a real deck', async () => {
		const base = repositoryFile('samples/pptx/data-story-ridership.pptx');
		const move = (file: EditedFile, isBack: boolean) => {
			const [first, second] = named(file.doc(SHOW), 'section').map(
				(section) => named(section, 'sldIdLst')[0]!,
			);
			if (isBack) first!.appendChild(named(second!, 'sldId')[0]!);
			else second!.insertBefore(named(first!, 'sldId').at(-1)!, second!.firstChild);
		};
		const mine = await editFile(base, (file) => move(file, false));
		const theirs = await editFile(base, (file) => move(file, true));
		const read = async (bytes: Uint8Array) => {
			const data = await new PptxHandler().load(Uint8Array.from(bytes).buffer);
			return data.sections!.map(({ name, slideIds }) => [name, slideIds]);
		};
		const open = await mergePptxSnapshots(base, mine, theirs);
		const overlaps = open.status === 'unresolved' ? open.overlaps! : [];
		expect(overlaps.map(({ where }) => where)).toEqual([
			'Section The headline, section What moved',
		]);
		for (const [side, file] of [
			['mine', mine],
			['theirs', theirs],
		] as const) {
			const choices = { [overlaps[0]!.id]: side };
			const bytes = bytesOf(await mergePptxSnapshots(base, mine, theirs, { choices }));
			expect(await auditPackage(bytes)).toEqual([]);
			expect(await read(bytes)).toEqual(await read(file));
		}
	});
});
