import { afterEach, describe, expect, it } from 'vitest';

import type { Person } from './test-support/shared-people';
import { leaveAll, meet, room } from './test-support/shared-people';

afterEach(leaveAll);

/** Enter behind a space, as an editor does it: the space goes first, then the break is put there. */
function enter(person: Person, space: number): void {
	person.type(space, '', 1);
	person.type(space, '\n');
}

function end(...people: readonly Person[]): string[] {
	meet(...people);
	people.forEach((person) => person.finish());
	meet(...people);
	return people.map(({ text }) => text);
}

describe('enter behind a space', () => {
	it.each([2, 3])('keeps two breaks at one place where they were put, of %i people', (count) => {
		const people = room('Total 120 euro net', count);
		const [one, other] = people.slice(-2) as [Person, Person];
		enter(one, 9);
		enter(other, 9);
		expect(end(...people)).toStrictEqual(people.map(() => 'Total 120\n\neuro net'));
		expect(people.some(({ isTold }) => isTold)).toBeFalsy();
	});

	it('leaves both to type on, each in the line that person made', () => {
		const [one, other] = room('Total 120 euro net') as [Person, Person];
		enter(one, 9);
		enter(other, 9);
		meet(one, other);
		one.type(11, 'Ann ');
		other.type(10, 'Bob ');
		expect(end(one, other)).toStrictEqual(Array(2).fill('Total 120\nBob \nAnn euro net'));
	});

	it.each([
		[10, 'dollar', 4, 'Total 120\ndollar net'],
		[6, '725', 3, 'Total 725\neuro net'],
	])('keeps the words beside it when somebody changes the one at %i', (at, word, gone, wanted) => {
		for (const [first, second] of [
			[0, 1],
			[1, 0],
		] as const) {
			const people = room('Total 120 euro net') as [Person, Person];
			enter(people[first], 9);
			people[second].type(at, word, gone);
			expect(end(...people)).toStrictEqual([wanted, wanted]);
			expect(people.some(({ isTold }) => isTold)).toBeFalsy();
		}
	});

	it('keeps the words apart when somebody else only takes the space out', () => {
		const [one, other] = room('Total 120 euro net') as [Person, Person];
		enter(one, 9);
		other.type(9, '', 1);
		expect(end(one, other)).toStrictEqual(Array(2).fill('Total 120\neuro net'));
	});

	it('puts the space back when a word of somebody else comes to stand there', () => {
		const [one, other] = room('Total 120 euro net') as [Person, Person];
		enter(other, 9);
		one.type(10, 'new ');
		expect(end(one, other)).toStrictEqual(Array(2).fill('Total 120 new \neuro net'));
	});
});

describe('two paragraphs that somebody joins', () => {
	it.each([
		[
			'takes one of them out',
			'one\ntwo\nthree\nfour',
			'one\ntwothree\nfour',
			'one\ntwo\nfour',
			/^one\ntwo ?four$/u,
		],
		[
			'puts one between them',
			'one\ntwo\nthree',
			'one\ntwothree',
			'one\ntwo\nnew\nthree',
			/^one\ntwo ?new\nthree$/u,
		],
	])('keeps what somebody else does who %s', (_name, start, joined, other, wanted) => {
		for (const [first, second] of [
			[0, 1],
			[1, 0],
		] as const) {
			const people = room(start) as [Person, Person];
			people[first].publish(joined);
			people[second].publish(other);
			const [text, same] = end(...people);
			expect(text).toMatch(wanted);
			expect(same).toBe(text);
			expect(people.some(({ isTold }) => isTold)).toBeFalsy();
		}
	});
});
