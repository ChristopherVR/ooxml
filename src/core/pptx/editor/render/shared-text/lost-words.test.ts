/** What was written next to a word that lost, or that an undo took out, stays and stays apart. */
import { afterEach, describe, expect, it, vi } from 'vitest';

import { leaveAll, meet, type Person, room } from './test-support/shared-people';
import { YDOC_TEXTS_KEY } from './word-notes';

/** What the room has for a word that is still being typed. */
const CHANGING = 6;

afterEach(() => {
	leaveAll();
	vi.useRealTimers();
});

function result(...people: Person[]): string {
	people.forEach((person) => person.finish());
	meet(...people);
	expect(people.map(({ text }) => text)).toStrictEqual(people.map(() => people[0]!.text));
	return people[0]!.text;
}

/** Somebody else's number stays, whoever has the lower id: the author of the other one. */
function changeBoth(start: string): { loser: Person; winner: Person } {
	const [winner, loser] = room(start) as [Person, Person];
	winner.type(6, '725', 3);
	winner.finish();
	loser.type(6, '150', 3);
	return { loser, winner };
}

describe('next to a word that lost', () => {
	it('keeps the word that its author typed in front of it', () => {
		const { loser, winner } = changeBoth('Total 120 euro');
		loser.type(6, 'about ');
		expect(result(winner, loser)).toMatch(/^Total (725 about|about 725) +euro$/u);
		expect([winner.isTold, loser.isTold]).toStrictEqual([false, true]);
	});

	it('keeps it also when its author had changed that word twice', () => {
		const { loser, winner } = changeBoth('Total 120 euro');
		loser.finish();
		loser.type(6, '180', 3);
		loser.type(6, 'about ');
		expect(result(winner, loser)).toMatch(/^Total (725 about|about 725) +euro$/u);
	});

	it('takes a letter out with it that was only put in front of it', () => {
		const { loser, winner } = changeBoth('Total 120 euro');
		loser.type(6, '9');
		expect(result(winner, loser)).toBe('Total 725 euro');
		expect(loser.isTold).toBe(true);
	});

	it('takes it out for everybody else when its author left in the middle of it', () => {
		vi.useFakeTimers();
		const [ann, bob, gone] = room('Total 120 euro', 3) as [Person, Person, Person];
		gone.type(6, '15', 3);
		ann.type(6, '725', 3);
		meet(ann, bob, gone);
		ann.finish();
		meet(ann, bob);
		expect(ann.text).toMatch(/^Total (15725|72515) euro$/u);
		vi.advanceTimersByTime(20_000);
		meet(ann, bob);
		expect([ann.text, bob.text]).toStrictEqual(['Total 725 euro', 'Total 725 euro']);
	});
});

describe('a word that is moved while it is typed', () => {
	it('is written once its author is done, with all its parts', () => {
		const [bob, ann] = room('Total 120 euro') as [Person, Person];
		const typing = ann.typing(6, '725', 3);
		typing.next();
		meet(bob, ann);
		bob.type(7, ' net');
		typing.next();
		meet(bob, ann);
		typing.next();
		expect(result(bob, ann)).toMatch(/^Total +(725 +net|net +725) +euro$/u);
		const notes = Object.values(ann.doc.getMap(YDOC_TEXTS_KEY).toJSON()).filter(Array.isArray);
		expect(notes.length).toBeGreaterThan(1);
		expect(notes.map(([kind]) => kind)).not.toContain(CHANGING);
	});
});

describe('an undo beside what somebody else wrote', () => {
	it('leaves a space between the words it brings together', () => {
		const [host, ann, bob] = room('one', 3) as [Person, Person, Person];
		ann.type(3, ' two');
		meet(host, ann, bob);
		bob.type(4, 'more', 3);
		bob.finish();
		meet(host, ann, bob);
		ann.undo();
		expect(result(host, ann, bob)).toBe('one more');
	});

	it('puts no space in a word that it only takes a letter out of', () => {
		const [ann, bob] = room('one two') as [Person, Person];
		ann.type(3, 's');
		meet(ann, bob);
		ann.undo();
		expect(result(ann, bob)).toBe('one two');
	});
});
