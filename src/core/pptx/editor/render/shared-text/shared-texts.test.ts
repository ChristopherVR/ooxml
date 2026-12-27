/** Several people change one text at the same moment: every word stays whole, and is there once. */
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { leaveAll, meet, type Person, room } from './test-support/shared-people';
import { shareTexts } from './shared-texts';

afterEach(leaveAll);

const START = 'alpha beta 150\ngamma delta';
const textsOf = (people: readonly Person[]): string[] => people.map(({ text }) => text);
/** What everybody has in the end, when they all have the same. */
function result(...people: Person[]): string {
	people.forEach((person) => person.finish());
	meet(...people);
	const [first, ...others] = textsOf(people);
	expect(others).toStrictEqual(others.map(() => first));
	return first!;
}

describe('two people change one word at the same moment', () => {
	it.each(['published', 'typed'])('keeps one whole number, %s', (how) => {
		const [ann, bob] = room('Total 120 euro') as [Person, Person];
		if (how === 'published') {
			ann.publish('Total 150 euro');
			bob.publish('Total 125 euro');
		} else {
			ann.type(6, '150', 3);
			bob.type(6, '125', 3);
		}
		const text = result(ann, bob);
		expect(['Total 150 euro', 'Total 125 euro']).toContain(text);
		// Only the one whose number went is told.
		expect([ann.isTold, bob.isTold]).toStrictEqual([text.includes('125'), text.includes('150')]);
	});

	it.each([
		['numbers', 'Total 120 euro', '150', '725'],
		['words', 'Total old euro', 'silver', 'clever'],
		['of which one starts like the other', 'Total 120 euro', '1250', '12'],
	])('keeps one of two that see each letter of the other: %s', (_name, start, one, other) => {
		const [ann, bob] = room(start) as [Person, Person];
		const hands = [ann.typing(6, one, 3), bob.typing(6, other, 3)];
		let isMore = true;
		while (isMore) {
			isMore = hands.map((hand) => !hand.next().done).includes(true);
			meet(ann, bob);
		}
		const text = result(ann, bob);
		expect([one, other].map((word) => `Total ${word} euro`)).toContain(text);
		const isFirst = text === `Total ${one} euro`;
		expect([ann.isTold, bob.isTold]).toStrictEqual([!isFirst, isFirst]);
	});

	it('leaves the word before the place alone where somebody types who had changed one there', () => {
		const [ann, bob] = room('alpha gamma delta') as [Person, Person];
		ann.type(6, 'gone', 5);
		meet(ann, bob);
		bob.publish('alpha mine gone delta');
		meet(ann, bob);
		bob.publish('alpha mine delta');
		meet(ann, bob);
		ann.type(11, 'n');
		meet(ann, bob);
		expect(result(ann, bob)).toMatch(/^alpha mine n ?delta$/u);
	});

	it.each(['publish', 'type'] as const)(
		'keeps none of a word that lost and that its author had changed twice: %s',
		(how) => {
			for (const isTurned of [false, true]) {
				const people = room('one gamma two') as [Person, Person];
				const [ann, bob] = isTurned ? ([people[1], people[0]] as const) : people;
				const write = (person: Person, word: string, gone: number): void =>
					how === 'publish' ? person.publish(`one ${word} two`) : person.type(4, word, gone);
				write(ann, 'mole', 5);
				write(ann, 'mice', 4);
				write(bob, 'lion', 5);
				expect(result(ann, bob)).toMatch(/^one (mice|lion) two$/u);
			}
		},
	);

	it('waits for what is still missing before it takes a word out', () => {
		const [ann, bob] = room('Total 120 euro') as [Person, Person];
		const updates: Uint8Array[] = [];
		bob.doc.on('update', (update: Uint8Array) => updates.push(update));
		ann.type(6, '150', 3);
		ann.finish();
		bob.type(6, '725', 3);
		bob.finish();
		updates.push(...updates.splice(0, 1));
		updates.reverse().forEach((update) => Y.applyUpdate(ann.doc, update, 'remote'));
		expect(result(ann, bob)).toMatch(/^Total (150|725) euro$/u);
	});

	it('says nothing when both wrote the same', () => {
		const [ann, bob] = room('Total 120 euro') as [Person, Person];
		ann.publish('Total 125 euro');
		bob.publish('Total 125 euro');
		expect(result(ann, bob)).toBe('Total 125 euro');
		expect([ann.isTold, bob.isTold]).toStrictEqual([false, false]);
	});

	it('keeps the changed word when the other one took the word out', () => {
		const [ann, bob] = room(START) as [Person, Person];
		ann.publish('alpha 150\ngamma delta');
		bob.publish('alpha better 150\ngamma delta');
		expect(result(ann, bob)).toBe('alpha better 150\ngamma delta');
	});

	it('keeps the words that were written beside a changed one', () => {
		const [ann, bob] = room(START) as [Person, Person];
		ann.publish('alpha beta 150\ngamma new delto');
		bob.publish('alpha beta 150\ngamma Xelta');
		expect(result(ann, bob)).toMatch(/^alpha beta 150\ngamma new (delto|Xelta)$/u);
	});

	it('takes one word in place of two for one of them changed', () => {
		const [ann, bob] = room(START) as [Person, Person];
		ann.publish('alpha 175\ngamma delta');
		bob.publish('alpha better 150\ngamma delta');
		expect(result(ann, bob)).toBe('alpha better 175\ngamma delta');
		expect([ann.isTold, bob.isTold]).toStrictEqual([false, false]);
	});

	it('keeps a word that is put in front of one somebody has just begun', () => {
		const [ann, bob] = room(START) as [Person, Person];
		ann.type(0, 'b', 5);
		meet(ann, bob);
		bob.publish('new b beta 150\ngamma delta');
		expect(result(ann, bob)).toBe('new b beta 150\ngamma delta');
		// Also what is written after that, without the new word beside it.
		bob.publish('one new b beta 150\ngamma delta');
		expect(result(ann, bob)).toBe('one new b beta 150\ngamma delta');
		expect([ann.isTold, bob.isTold]).toStrictEqual([false, false]);
	});

	it('merges what they did to the other words', () => {
		const [ann, bob] = room(START) as [Person, Person];
		ann.publish('alpha one beta 175\ngamma delta');
		bob.publish('alpha beta 190\ngamma two delta');
		expect(result(ann, bob)).toMatch(/^alpha one beta (175|190)\ngamma two delta$/u);
	});

	it('keeps one of three versions, whoever hears of which first', () => {
		for (const order of [
			[0, 1, 2],
			[2, 1, 0],
			[1, 2, 0],
		]) {
			const people = room('Total 120 euro', 3);
			['150', '125', '999'].forEach((sum, index) => people[index]!.publish(`Total ${sum} euro`));
			const updates = people.map(({ doc }) => Y.encodeStateAsUpdate(doc));
			people.forEach(({ doc }, index) => {
				const from = order.map((place) => (place + index) % 3);
				from.forEach((place) => Y.applyUpdate(doc, updates[place]!, 'remote'));
			});
			expect(result(...people)).toMatch(/^Total (150|125|999) euro$/u);
		}
	});
});

describe('two people break and type in one paragraph', () => {
	it('has the words after the break once when both break it there', () => {
		const [ann, bob] = room('one two three') as [Person, Person];
		ann.publish('one two\nthree');
		bob.publish('one two\nthree four');
		expect(result(ann, bob).match(/three/gu)).toHaveLength(1);
		expect(result(ann, bob).match(/four/gu)).toHaveLength(1);
	});

	it('keeps what both typed where one broke the paragraph', () => {
		const [ann, bob] = room('one two three') as [Person, Person];
		ann.publish('one two mine\nthree');
		bob.publish('one two theirs three');
		const words = result(ann, bob).split(/\s+/u).filter(Boolean).sort();
		expect(words).toStrictEqual(['mine', 'one', 'theirs', 'three', 'two']);
	});

	it('puts one space there, also when each letter comes by itself', () => {
		const [ann, bob] = room('one end') as [Person, Person];
		const hands = [ann.typing(3, ' mine'), bob.typing(3, ' theirs')];
		let isMore = true;
		while (isMore) {
			isMore = hands.map((hand) => !hand.next().done).includes(true);
			meet(ann, bob);
		}
		const text = result(ann, bob);
		expect(text.split(/\s+/u).sort()).toStrictEqual(['end', 'mine', 'one', 'theirs']);
		expect(text).not.toMatch(/ {3}/u);
	});

	it('puts a space between words that two people typed at one place', () => {
		const [ann, bob] = room('one') as [Person, Person];
		ann.type(3, ' mine');
		bob.type(3, ' theirs');
		expect(result(ann, bob).split(/\s+/u).sort()).toStrictEqual(['mine', 'one', 'theirs']);
	});
});

it('takes back only the own change', () => {
	const [ann, bob] = room(START) as [Person, Person];
	ann.type(6, 'best', 4);
	meet(ann, bob);
	bob.publish('alpha best 150\ngamma delta more');
	meet(ann, bob);
	ann.undo();
	expect(result(ann, bob)).toBe('alpha beta 150\ngamma delta more');
});

it('shows whole words to somebody who only looks, and writes nothing for them', () => {
	const [ann, bob, eve] = room('Total 120 euro', 3) as [Person, Person, Person];
	ann.publish('Total 150 euro');
	bob.publish('Total 125 euro');
	const written: unknown[] = [];
	for (const { doc } of [ann, bob]) {
		Y.applyUpdate(eve.doc, Y.encodeStateAsUpdate(doc), 'remote');
	}
	eve.doc.on('update', (update: Uint8Array) => written.push(update));
	expect(eve.text).toMatch(/^Total (150|125) euro$/u);
	expect(written).toStrictEqual([]);
});

describe('with a page of a released version in the room', () => {
	it('leaves its text to it, and keeps all words of both', () => {
		const [ann, old] = room(START, 2, [1]) as [Person, Person];
		ann.publish('alpha one beta 150\ngamma delta');
		old.publish('alpha beta 150\ngamma delta two');
		expect(result(ann, old)).toBe('alpha one beta 150\ngamma delta two');
	});
});

describe('notes that somebody else made up', () => {
	const NOTES = 'pptx:texts';
	const idOf = ({ body }: Person): string => {
		const { client, clock } = body._item!.id;
		return `${client}.${clock}`;
	};

	it('ignores values and keys that are none', () => {
		const [ann, eve] = room(START) as [Person, Person];
		eve.doc.transact(() => {
			const map = eve.doc.getMap(NOTES);
			const id = idOf(eve);
			[
				1,
				'x',
				null,
				[],
				[0],
				[9, 1, 1, 1, 1],
				[0, -1, 1, 1, 1],
				[0, 1.5, 1, 1, 1],
				{ a: 1 },
			].forEach((value, index) => map.set(`${id}/66.${index}`, value));
			['~', '~x', '~99999999999999999999', '/', `${id}/`, `${id}/1`, '__proto__'].forEach((key) =>
				map.set(key, 1),
			);
		});
		expect(result(ann, eve)).toBe(START);
	});

	it('takes nobody\u2019s words out for notes about letters that nobody wrote', () => {
		const [ann, eve] = room(START) as [Person, Person];
		ann.publish(`${START} own`);
		meet(ann, eve);
		eve.doc.transact(() => {
			const map = eve.doc.getMap(NOTES);
			map.set('~66', 1);
			for (let index = 0; index < 500; index++) {
				const next = ((index + 1) % 500) * 5;
				map.set(`${idOf(eve)}/66.${index * 5}`, [0, 5, 66, next, 5, 10, 0, 2 ** 40]);
			}
		});
		expect(result(ann, eve)).toBe(`${START} own`);
	});
});

it('stops when the last session of a document is over', () => {
	const doc = new Y.Doc();
	const [first, second] = [shareTexts(doc), shareTexts(doc)];
	const listeners = (): number =>
		(doc as unknown as { _observers: Map<string, Set<unknown>> })._observers.get(
			'beforeObserverCalls',
		)?.size ?? 0;
	expect(listeners()).toBe(1);
	first();
	first();
	expect(listeners()).toBe(1);
	second();
	expect(listeners()).toBe(0);
});
