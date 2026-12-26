import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import type { Block, Paragraph } from '../model';
import { SharedList } from '../ui/yjs-shared-list';
import { mergeStories, RoomStories } from './index';
import { storyBlocks, takeStory } from './story-model';

const run = (text: string, format: object = {}) => ({ text, ...format });
const paragraph = (id: string, ...runs: object[]): Paragraph =>
	({ type: 'paragraph', id, runs }) as Paragraph;
const textOf = (block: Block | undefined): string =>
	block?.type === 'paragraph'
		? block.runs.map(({ text }) => text).join('')
		: (block?.rows ?? [])
				.map((row) => row.map((cell) => cell.paragraphs.map(textOf).join('/')).join('|'))
				.join('\n');
const table = (...rows: string[][]): Block =>
	({
		type: 'table',
		id: 't',
		rows: rows.map((row) =>
			row.map((text) => ({ paragraphs: [paragraph(`c-${text}`, run(text))] })),
		),
	}) as unknown as Block;

let nextId = 0x10000000;
/** One person in a room; `earlier` is an editor that knows only whole records. */
class Person {
	readonly doc = new Y.Doc();
	readonly attributes: Y.Map<unknown>;
	readonly stories: RoomStories | undefined;
	readonly list: SharedList;
	readonly undo: Y.UndoManager;
	constructor(earlier = false) {
		this.doc.clientID = nextId++;
		this.attributes = this.doc.getMap('docx:attributes');
		this.stories = earlier ? undefined : new RoomStories(this.doc);
		this.list = new SharedList(
			this.attributes,
			'noteParts',
			this.doc.getXmlFragment('docx:body'),
			this.stories,
		);
		this.undo = new Y.UndoManager([this.attributes, this.list.records], {
			trackedOrigins: new Set(['me']),
			captureTimeout: 0,
		});
		if (this.stories) this.stories.onWrite = (text) => this.undo.addToScope(text);
	}
	get blocks(): Block[] {
		return (JSON.parse(String(this.list.value())) as { footnotes: { blocks: Block[] }[] })
			.footnotes[0]!.blocks;
	}
	get text(): string {
		return this.blocks.map(textOf).join('\n');
	}
	edit(change: (blocks: Block[]) => Block[] | void): void {
		const before = this.list.value();
		const parts = JSON.parse(String(before)) as { footnotes: { blocks: Block[] }[] };
		const blocks = parts.footnotes[0]!.blocks;
		parts.footnotes[0]!.blocks = change(blocks) ?? blocks;
		const after = JSON.stringify(parts);
		this.list.prepare(before, after);
		this.doc.transact(() => this.list.store(before, after), 'me');
	}
	/** Types `text` at `at` in the first run of a paragraph. */
	type(at: number, text: string, index = 0): void {
		this.edit((blocks) => {
			const first = (blocks[index] as Paragraph).runs[0]!;
			first.text = first.text.slice(0, at) + text + first.text.slice(at);
		});
	}
}
/** A room with one footnote of `blocks`, and the people in it. */
function room(blocks: Block[], ...earlier: boolean[]): Person[] {
	const source = new Y.Doc();
	const body = source.getXmlFragment('docx:body');
	const reference = new Y.XmlElement('noteReference');
	body.insert(0, [reference]);
	reference.setAttribute('kind', 'footnote');
	reference.setAttribute('id', '2');
	source
		.getMap('docx:attributes')
		.set('noteParts', JSON.stringify({ footnotes: [{ id: '2', blocks }] }));
	return earlier.map((old) => {
		const person = new Person(old);
		Y.applyUpdate(person.doc, Y.encodeStateAsUpdate(source));
		return person;
	});
}
/** Brings the changes of all to all, in the order of `people`, and lets each put the stores right. */
function meet(...people: Person[]): void {
	for (let round = 0; round < 3; round++) {
		const updates = people.map(({ doc }) => Y.encodeStateAsUpdate(doc));
		for (const { doc } of people) for (const update of updates) Y.applyUpdate(doc, update);
		for (const { list } of people) list.settle();
	}
	for (const person of people) {
		expect(person.list.value()).toBe(people[0]!.list.value());
		// What an editor of an earlier version reads says the same.
		expect(person.attributes.get('noteParts')).toBe(person.list.value());
	}
}
const apart = (change: (a: Person, b: Person) => void, blocks: Block[]) => {
	const results = [false, true].map((turned) => {
		const [a, b] = room(blocks, false, false) as [Person, Person];
		change(a, b);
		if (turned) meet(b, a);
		else meet(a, b);
		return a;
	});
	expect(results[0]!.text).toBe(results[1]!.text);
	return results[0]!;
};

describe('a story as shared parts', () => {
	it('gives the blocks back as they were', () => {
		const blocks = [
			paragraph('p', run('plain '), run('bold', { bold: true, color: 'FF0000' })),
			{
				...paragraph(
					'q',
					run('x', { colorTheme: { token: 'accent1', tint: 0.5 } }),
					run('', { image: { relId: 'r', widthPx: 1 } }),
					run('3', { field: { instr: 'PAGE' } }),
					run('', { italic: true }),
				),
				align: 'center',
				tabStops: [{ posTwips: 720, align: 'left' }],
			},
			table(['a', 'b'], ['c', 'd']),
		] as Block[];
		expect(storyBlocks(takeStory(blocks))).toEqual(blocks);
	});

	it('keeps a table whole whose cells hold one paragraph in two versions', () => {
		const two = table(['a', 'b']) as unknown as { rows: { paragraphs: Paragraph[] }[][] };
		two.rows[0]![1]!.paragraphs[0]!.id = 'c-a';
		expect(storyBlocks(takeStory([two as unknown as Block]))).toEqual([two]);
	});
});

describe('two people in one note', () => {
	it('keep every letter both type, in the first edit of it too', () => {
		const a = apart(
			(a, b) => {
				a.type(0, 'So ');
				b.type(4, '!');
				b.type(5, '?');
			},
			[paragraph('p', run('note'))],
		);
		expect(a.text).toBe('So note!?');
	});

	it('keep what both type in one place, and in one word that the other deletes around', () => {
		const a = apart(
			(a, b) => {
				a.edit((blocks) => {
					(blocks[0] as Paragraph).runs[0]!.text = 'one  three';
				});
				b.type(5, 'XY');
			},
			[paragraph('p', run('one two three'))],
		);
		expect(a.text).toBe('one XY three');
	});

	it('keep formatting of one and text of the other', () => {
		const a = apart(
			(a, b) => {
				a.edit(() => [paragraph('p', run('one '), run('two', { bold: true }))]);
				b.type(7, '!');
				b.edit((blocks) => [{ ...(blocks[0] as Paragraph), align: 'center' } as Block]);
			},
			[paragraph('p', run('one two'))],
		);
		expect(a.blocks[0]).toMatchObject({
			align: 'center',
			runs: [{ text: 'one ' }, { text: 'two', bold: true }, { text: '!' }],
		});
	});

	it('keep new paragraphs of both, though they gave them one id', () => {
		const add = (text: string) => (blocks: Block[]) => [...blocks, paragraph('new', run(text))];
		const a = apart(
			(a, b) => {
				a.edit(add('by a'));
				b.edit(add('by b'));
			},
			[paragraph('p', run('note'))],
		);
		expect(a.text.split('\n').sort()).toEqual(['by a', 'by b', 'note']);
		expect(new Set(a.blocks.map(({ id }) => id)).size).toBe(3);
		a.type(0, 'x', 1);
		expect(a.blocks).toHaveLength(3);
	});

	it('keep what each types in a cell, and a row that one adds', () => {
		const a = apart(
			(a, b) => {
				a.edit((blocks) => {
					const { rows } = blocks[0] as unknown as { rows: { paragraphs: Paragraph[] }[][] };
					rows[0]![0]!.paragraphs[0]!.runs[0]!.text = 'a1';
					rows.push([{ paragraphs: [paragraph('n', run('new'))] }]);
				});
				b.edit((blocks) => {
					const { rows } = blocks[0] as unknown as { rows: { paragraphs: Paragraph[] }[][] };
					rows[0]![0]!.paragraphs[0]!.runs[0]!.text = '0a';
					rows[1]![1]!.paragraphs[0]!.runs[0]!.text = 'd2';
				});
			},
			[table(['a', 'b'], ['c', 'd'])],
		);
		expect(a.text).toBe('0a1|b\nc|d2\nnew');
	});

	it('keep the text of rows that both add at once', () => {
		const row = (text: string) => (blocks: Block[]) => {
			(blocks[0] as unknown as { rows: unknown[] }).rows.push([
				{ paragraphs: [paragraph(text, run(text))] },
			]);
		};
		const a = apart(
			(a, b) => {
				a.edit(row('mine'));
				b.edit(row('yours'));
			},
			[table(['a', 'b'])],
		);
		expect(a.text).toContain('mine');
		expect(a.text).toContain('yours');
	});

	it('never splits a letter of two halves', () => {
		const a = apart(
			(a, b) => {
				a.edit(() => [paragraph('p', run('x\u{1F601}y'))]);
				b.type(0, '\u{1F602}');
			},
			[paragraph('p', run('x\u{1F600}y'))],
		);
		expect(a.text).toBe('\u{1F602}x\u{1F601}y');
	});

	it('take back only their own text, before and after they meet', () => {
		const [a, b] = room([paragraph('p', run('note'))], false, false) as [Person, Person];
		a.type(0, 'A');
		meet(a, b);
		b.type(5, 'B');
		meet(a, b);
		a.undo.undo();
		meet(a, b);
		expect(b.text).toBe('noteB');
		a.undo.redo();
		b.undo.undo();
		meet(a, b);
		expect(a.text).toBe('Anote');
		b.undo.redo();
		meet(a, b);
		expect(a.text).toBe('AnoteB');
	});

	it('agree after any edits in any order', () => {
		let seed = 7;
		const random = (below: number) => (seed = (seed * 48271) % 2147483647) % below;
		for (let round = 0; round < 40; round++) {
			const people = room(
				[paragraph('p', run('one two three')), paragraph('q', run('four', { bold: true }))],
				false,
				false,
				false,
			);
			for (let step = 0; step < 12; step++) {
				const person = people[random(3)]!;
				const letter = String.fromCharCode(97 + random(26));
				person.edit((blocks) => {
					const index = random(blocks.length);
					const block = blocks[index] as Paragraph;
					const kind = random(6);
					const at = random((block.runs[0]?.text.length ?? 0) + 1);
					if (kind < 3 && block.runs[0])
						block.runs[0].text =
							block.runs[0].text.slice(0, at) + letter + block.runs[0].text.slice(at);
					else if (kind === 3 && block.runs[0]) block.runs[0].text = block.runs[0].text.slice(at);
					else if (kind === 4) blocks.splice(index, 0, paragraph(`n${step}`, run(letter)));
					else if (blocks.length > 1) blocks.splice(index, 1);
				});
				if (random(4) === 0) meet(people[random(3)]!, people[(round + step) % 3]!);
			}
			meet(...people);
			meet(...[...people].reverse());
		}
	});
});

it.each([
	['nothing of a story', () => new Y.XmlElement('image')],
	['a table of nothing', () => table1('null')],
	['a table without rows', () => table1('{"rows":5}')],
	['a table with an empty row', () => table1('{"rows":[null,[]]}')],
	['a table of no JSON', () => table1('{')],
])('shows the record where somebody put %s in the text', (_name, junk) => {
	const [a, b] = room([paragraph('p', run('note'))], false, false) as [Person, Person];
	a.type(4, '!');
	const name = [...a.doc.share.keys()].find((key) => key.startsWith('docx:story:'))!;
	a.doc.getXmlFragment(name).insert(0, [junk()]);
	meet(a, b);
	expect(b.blocks.filter(({ type }) => type === 'paragraph').map(textOf)).toContain('note!');
	b.edit((blocks) => [...blocks, paragraph('q', run('more'))]);
	meet(a, b);
	expect(a.text).toContain('more');
});
function table1(value: string): Y.XmlElement {
	const element = new Y.XmlElement('table');
	element.setAttribute('table', value);
	element.insert(0, [new Y.XmlElement('paragraph')]);
	return element;
}

describe('with an editor of an earlier version in the room', () => {
	it('everybody has what each changed in turn', () => {
		const [a, old, b] = room([paragraph('p', run('note'))], false, true, false) as [
			Person,
			Person,
			Person,
		];
		a.type(0, 'A');
		meet(a, old, b);
		expect(old.text).toBe('Anote');
		old.type(5, 'O');
		meet(a, old, b);
		expect([a.text, b.text]).toEqual(['AnoteO', 'AnoteO']);
		b.type(6, 'B');
		a.type(0, '>');
		meet(a, old, b);
		expect([a.text, old.text]).toEqual(['>AnoteOB', '>AnoteOB']);
		old.edit(() => [paragraph('p', run('Anote'))]);
		meet(a, old, b);
		expect([a.text, old.text]).toEqual(['Anote', 'Anote']);
		a.type(5, '.');
		meet(a, old, b);
		expect(old.text).toBe('Anote.');
	});

	it('takes a change by one that knows no records once, though each editor sees it first', () => {
		const people = room([paragraph('p', run('note'))], false, false, false);
		people[0]!.type(4, ' A');
		meet(...people);
		const old = new Y.Doc();
		Y.applyUpdate(old, Y.encodeStateAsUpdate(people[0]!.doc));
		const attributes = old.getMap<string>('docx:attributes');
		attributes.set('noteParts', attributes.get('noteParts')!.replace('note A', 'note A old'));
		const update = Y.encodeStateAsUpdate(old);
		// All of them put the shared text right before they hear of one another.
		for (const { doc, list } of people) {
			Y.applyUpdate(doc, update);
			list.settle();
		}
		meet(...people);
		expect(people.map(({ text }) => text)).toEqual(['note A old', 'note A old', 'note A old']);
		people[1]!.type(10, ' B');
		people[2]!.type(0, 'C ');
		meet(...people);
		expect(people[0]!.text).toBe('C note A old B');
	});

	it('of a change at the same time one version stays, whole, for everybody', () => {
		for (const first of [false, true]) {
			const people = room([paragraph('p', run('note'))], first, !first) as [Person, Person];
			people[0].type(0, 'A');
			people[1].type(4, 'B');
			meet(...people);
			expect(['Anote', 'noteB']).toContain(people[0].text);
		}
	});
});

it('merges what two people made of one story', () => {
	const base = [paragraph('p', run('one two'))];
	const merged = mergeStories(
		base,
		[paragraph('p', run('one two!'))],
		[paragraph('p', run('zero one two')), paragraph('q', run('more'))],
	);
	expect(merged?.map(textOf)).toEqual(['zero one two!', 'more']);
	expect(mergeStories(base, 5, base)).toBeUndefined();
	expect(mergeStories([null], base, base)).toBeUndefined();
});

it('keeps what one made in two places around what the other took out', () => {
	const merged = mergeStories(
		[paragraph('p', run('alpha beta gamma'))],
		[paragraph('p', run('alpha gamma'))],
		[paragraph('p', run('B alpha beta gamma C'))],
	);
	expect(merged?.map(textOf)).toEqual(['B alpha gamma C']);
});

it('undoes a new paragraph without what somebody else wrote in it', () => {
	const [first, added] = [paragraph('p', run('note')), paragraph('q', run('New'))];
	const written = [first, paragraph('q', run('New by B'))];
	expect(mergeStories([first, added], [first], written, true)?.map(textOf)).toEqual([
		'note',
		' by B',
	]);
	expect(mergeStories([first, added], [first], [first, added], true)?.map(textOf)).toEqual([
		'note',
	]);
	const base = [first];
	expect(mergeStories([null], base, base)).toBeUndefined();
});
