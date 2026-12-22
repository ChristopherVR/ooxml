import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { SharedList } from './yjs-shared-list';

const note = (id: string, text = id) => ({ id, blocks: [{ type: 'paragraph', runs: [{ text }] }] });
const ODD: unknown[] = [5, null, 'text', [], {}, { id: 1, blocks: [] }, { id: '3' }];

/** A fixed sequence of numbers below 1. */
function sequence(seed: number): () => number {
	let state = seed;
	return () => (state = (Math.imul(state, 48271) >>> 0) % 2147483647) / 2147483647;
}

function room(seed: number) {
	const next = sequence(seed + 1);
	const pick = <T>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
	const ids = ['1', '2', '3', '__proto__', '\ud800'];
	const some = () => (next() < 0.7 ? note(pick(ids), pick(['x', 'y'])) : pick(ODD));
	const list = () => (next() < 0.8 ? Array.from({ length: 4 }, some) : pick(ODD));
	const doc = new Y.Doc();
	const body = doc.getXmlFragment('body');
	for (const id of ids) {
		if (next() < 0.5) continue;
		const reference = new Y.XmlElement('noteReference');
		reference.setAttribute('kind', pick(['footnote', 'endnote']));
		reference.setAttribute('id', id);
		body.push([reference]);
	}
	const attributes = doc.getMap('attributes');
	attributes.set(
		'noteParts',
		next() < 0.9
			? JSON.stringify({ endnotes: list(), footnotes: list() })
			: pick(['{', 'null', '5']),
	);
	const records = doc.getMap<string>('docx:notes');
	const recorded = doc.getMap<true>('docx:notes:recorded');
	for (const kind of ['footnotes', 'endnotes', 'others'])
		for (const id of ids) {
			const key = `${kind}:${id}`;
			if (next() < 0.4) recorded.set(key, true);
			if (next() < 0.5)
				records.set(
					key,
					next() < 0.9 ? JSON.stringify(next() < 0.6 ? note(id, 'z') : some()) : '{',
				);
		}
	return { doc, attributes, notes: new SharedList(attributes, 'noteParts', body) };
}

it('settles any content of a room at once', () => {
	for (let seed = 0; seed < 500; seed++) {
		const { doc, attributes, notes } = room(seed);
		const value = notes.value();
		notes.settle();
		expect(attributes.get('noteParts'), `seed ${seed}`).toBe(value);
		expect(notes.value(), `seed ${seed}`).toBe(value);
		let writes = 0;
		doc.on('update', () => writes++);
		notes.settle();
		expect(writes, `seed ${seed}`).toBe(0);
	}
});

interface Section {
	endsAtBlockId: string;
	headers: { default: { blocks: { runs: { text: string }[] }[] } };
}
type ListName = 'sectionParts' | 'sections';
const blocks = (text: string) => [{ type: 'paragraph', id: 'p', runs: [{ text }] }];
const layout = (endsAtBlockId: string, more: object = {}) => ({
	endsAtBlockId,
	type: 'nextPage',
	pageWidthTwips: 12240,
	pageHeightTwips: 15840,
	orientation: 'portrait',
	marginTopTwips: 1440,
	marginRightTwips: 1440,
	marginBottomTwips: 1440,
	marginLeftTwips: 1440,
	columns: { count: 1, equalWidth: true },
	...more,
});

/** Two people in one room, each with what they last saw of a list. */
function two(name: ListName, start: unknown) {
	const docs = [new Y.Doc(), new Y.Doc()] as const;
	docs[0].getMap('attributes').set(name, JSON.stringify(start));
	const meet = () => {
		for (const [from, to] of [docs, [docs[1], docs[0]]] as const)
			Y.applyUpdate(to, Y.encodeStateAsUpdate(from, Y.encodeStateVector(to)));
	};
	meet();
	const lists = docs.map(
		(doc) => new SharedList(doc.getMap('attributes'), name, doc.getXmlFragment('body')),
	);
	const edit = (who: 0 | 1, change: (value: Section[]) => unknown) => {
		const before = lists[who]!.value();
		const after = JSON.stringify(change(JSON.parse(String(before))));
		lists[who]!.prepare(before, after);
		lists[who]!.store(before, after);
	};
	const end = () => {
		for (let round = 0; round < 3; round++) {
			meet();
			for (const list of lists) list.settle();
		}
		meet();
		expect(lists[0]!.value()).toBe(lists[1]!.value());
		expect(lists.map((list) => list.behind)).toEqual([false, false]);
		return JSON.parse(String(lists[0]!.value()));
	};
	return { edit, end };
}

it('keeps a header and a footer that two people write at once', () => {
	const room = two('sectionParts', [{ endsAtBlockId: 'a' }]);
	room.edit(0, ([last]) => [
		{ ...last, headers: { default: { partName: 'word/header7.xml', blocks: blocks('head') } } },
	]);
	room.edit(1, ([last]) => [
		{ ...last, footers: { default: { partName: 'word/footer9.xml', blocks: blocks('foot') } } },
	]);
	const [section] = room.end();
	expect(section.headers.default.blocks[0].runs[0].text).toBe('head');
	expect(section.footers.default.blocks[0].runs[0].text).toBe('foot');
});

it('gives a part one content in every section that uses it', () => {
	const part = (text: string) => ({
		headers: { default: { partName: 'word/header1.xml', blocks: blocks(text) } },
	});
	const start = [
		{ endsAtBlockId: 'a', ...part('old') },
		{ endsAtBlockId: 'b', ...part('old') },
	];
	const room = two('sectionParts', start);
	for (const who of [0, 1] as const)
		room.edit(who, (all) => all.map((section) => ({ ...section, ...part(`by ${who}`) })));
	const texts = room
		.end()
		.map((section: Section) => section.headers.default.blocks[0]!.runs[0]!.text);
	expect(texts[0]).toMatch(/^by [01]$/);
	expect(texts[1]).toBe(texts[0]);
});

it.each([0, 1] as const)(
	'keeps the text of a header beside a new break of the other (%i)',
	(who) => {
		const part = (text: string) => ({
			headers: { default: { partName: 'word/header1.xml', blocks: blocks(text) } },
		});
		const room = two('sectionParts', [{ endsAtBlockId: 'z', ...part('old') }]);
		room.edit(who, ([last]) => [{ ...last, endsAtBlockId: 'a' }, last]);
		room.edit(who ? 0 : 1, ([last]) => [{ ...last, ...part('new') }]);
		const sections: Section[] = room.end();
		expect(sections.map(({ headers }) => headers.default.blocks[0]!.runs[0]!.text)).toEqual([
			'new',
			'new',
		]);
	},
);

it.each([0, 1] as const)(
	'keeps the text of a header whose last section goes while the other adds one (%i)',
	(who) => {
		const part = { default: { partName: 'word/header1.xml', blocks: blocks('kept') } };
		const start = [{ endsAtBlockId: 'a', headers: part }, { endsAtBlockId: 'z' }];
		const room = two('sectionParts', start);
		room.edit(who, ([, last]) => [last]);
		room.edit(who ? 0 : 1, ([first, last]) => [first, { ...last, headers: part }]);
		const sections: Section[] = room.end();
		expect(sections.at(-1)!.headers.default.blocks[0]!.runs[0]!.text).toBe('kept');
	},
);

it('drops a header that no section has any more', () => {
	const headers = { default: { partName: 'word/header1.xml', blocks: blocks('gone') } };
	const room = two('sectionParts', [{ endsAtBlockId: 'z', headers }]);
	room.edit(0, () => [{ endsAtBlockId: 'z' }]);
	expect(room.end()).toEqual([{ endsAtBlockId: 'z' }]);
});

it('takes no slot but the three that a section has', () => {
	const part = { partName: 'word/header1.xml', blocks: blocks('x') };
	const room = two('sectionParts', [
		{ endsAtBlockId: 'z', headers: { default: part, odd: part }, footers: { constructor: part } },
	]);
	room.edit(0, ([last]) => [{ ...last, headers: { ...last!.headers, 'a:b': part } }]);
	expect(room.end()).toEqual([
		{ endsAtBlockId: 'z', headers: { default: part }, footers: undefined },
	]);
});

it('keeps two settings of one section, and a turned page whole', () => {
	const room = two('sections', [layout('z')]);
	room.edit(0, () => [
		layout('z', { pageWidthTwips: 15840, pageHeightTwips: 12240, orientation: 'landscape' }),
	]);
	room.edit(1, () => [
		layout('z', { pageWidthTwips: 11906, pageHeightTwips: 16838, marginLeftTwips: 720 }),
	]);
	const [section] = room.end();
	expect(section.marginLeftTwips).toBe(720);
	expect([
		['landscape', 15840, 12240],
		['portrait', 11906, 16838],
	]).toContainEqual([section.orientation, section.pageWidthTwips, section.pageHeightTwips]);
});

it('keeps the section breaks that two people insert', () => {
	const room = two('sections', [layout('z')]);
	room.edit(0, ([last]) => [{ ...last, endsAtBlockId: 'c' }, last]);
	room.edit(1, ([last]) => [{ ...last, endsAtBlockId: 'a' }, last]);
	const ends = room.end().map((section: Section) => section.endsAtBlockId);
	expect(ends.slice(0, -1).toSorted()).toEqual(['a', 'c']);
	expect(ends).toHaveLength(3);
});

it('settles hostile page setup and parts at once', () => {
	const odd: unknown[] = [5, null, 'x', [], {}, { count: -1 }, 'auto'];
	for (const name of ['sections', 'sectionParts'] as const)
		for (let seed = 0; seed < 300; seed++) {
			const next = sequence(seed + 1);
			const pick = <T>(items: readonly T[]): T => items[Math.floor(next() * items.length)]!;
			const ends = ['a', 'b', '', '__proto__'];
			const doc = new Y.Doc();
			const attributes = doc.getMap('attributes');
			const section = () =>
				next() < 0.8
					? layout(pick(ends), { [pick(['columns', 'type', 'x'])]: pick(odd) })
					: pick(odd);
			attributes.set(
				name,
				next() < 0.9
					? JSON.stringify(Array.from({ length: 3 }, section))
					: pick(['{', 'null', '5']),
			);
			const records = doc.getMap<string>(`docx:${name}`);
			for (const list of ['ends', 'page', 'columns', 'headers', 'marginLeftTwips'])
				for (const end of ends) {
					if (next() < 0.5) continue;
					const id = list === 'headers' ? `${pick(['default', 'first'])}:${end}` : end;
					const value = {
						id,
						endsAtBlockId: pick(ends),
						pageWidthTwips: pick(odd),
						part: { partName: 'word/header1.xml', blocks: pick([blocks('x'), odd]) },
					};
					records.set(`${list}:${id}`, JSON.stringify(value));
				}
			const shared = new SharedList(attributes, name, doc.getXmlFragment('body'));
			const value = shared.value();
			shared.settle();
			expect(shared.value(), `${name} ${seed}`).toBe(value);
			let writes = 0;
			doc.on('update', () => writes++);
			shared.settle();
			expect(writes, `${name} ${seed}`).toBe(0);
		}
});
