// Check Diagram's saved issues when the shape they name goes or changes its number in the room.
import { describe, expect, it } from 'vitest';
import type { VisioEdit } from '../edit';
import { cell, rectangle, shape } from '../test-fixtures';
import { drawingWithValidation, filterRules } from '../validation-test-fixtures';
import {
	type DocPeer,
	converge,
	convergeStable,
	joinFrom,
	seedPeer,
} from './test-support/doc-peers';

const box = (id: string, x: number) =>
	shape(
		id,
		cell('PinX', x) + cell('PinY', 2) + cell('Width', 1) + cell('Height', 1) + rectangle,
		'Type="Shape"',
	);
const drawing = () => {
	const validation = filterRules(['TRUE']);
	validation.issues = ['1', '2'].map((id) => ({
		id,
		ignored: true,
		target: { pageId: '0', shapeId: id },
		rule: { ruleSetId: '1', ruleId: '1' },
	}));
	return drawingWithValidation(validation, {
		pages: [{ id: '0', contents: `<Shapes>${box('1', 1)}${box('2', 4)}</Shapes>` }],
	});
};
const draw = (shapeId: string, x: number): VisioEdit => ({
	type: 'create-rectangle',
	pageId: '0',
	shapeId,
	x,
	y: 1,
	width: 1,
	height: 1,
});
const remove: VisioEdit = { type: 'delete-shape', pageId: '0', shapeId: '2' };
const ignoring = (ruleId: string, shapeId: string): VisioEdit => ({
	type: 'record-validation',
	rules: [{ ruleSetId: '1', ruleId, issues: [{ pageId: '0', shapeId }] }],
});
const issues = async (peer: DocPeer) =>
	(await peer.model()).validation!.issues!.map(({ target }) => target!.shapeId);
const left = async (peer: DocPeer) =>
	(await peer.model()).pages[0]!.shapes.map((item) => `${item.id}@${item.transform[4]}`).sort();

describe("a drawing's saved issues in a room", () => {
	it('go with a shape a collaborator deletes', async () => {
		const a = await seedPeer(await drawing());
		const b = await joinFrom(a, 'b');
		await a.edit(remove);
		await converge(a, b);
		expect(await issues(b)).toEqual(['1']);
	});

	// Whichever peer's copy of the part wins, so both orders of the client numbers are tried.
	it.each([
		[1, 2],
		[2, 1],
	])('never reach a new shape with the freed ID (clients %i, %i)', async (first, second) => {
		const a = await seedPeer(await drawing());
		const b = await joinFrom(a, 'b');
		a.doc.clientID = first;
		b.doc.clientID = second;
		// At the same time: one peer deletes a shape and draws another that gets its ID, and the
		// other saves an issue of its own, with the old list around it.
		await a.edit(remove);
		await a.edit(draw('2', 7));
		await b.edit(ignoring('1', '1'), {
			type: 'ignore-validation',
			target: { issueId: '1' },
			ignored: false,
		});
		await converge(a, b);
		for (const peer of [a, b]) {
			expect(await left(peer)).toEqual(['1@0.5', '2@6.5']);
			expect(await issues(peer)).toEqual(['1']);
		}
	});

	it('follow a shape that two peers gave the same ID', async () => {
		const a = await seedPeer(await drawing());
		const b = await joinFrom(a, 'b');
		// The lowest key keeps the ID, so the shape of the peer that saved the issue is renumbered.
		await a.edit(draw('3', 7));
		await a.edit(ignoring('1', '3'));
		await b.edit(draw('3', 1));
		await convergeStable(a, b);
		for (const peer of [a, b]) {
			const shapes = (await peer.model()).pages[0]!.shapes;
			const [named] = await issues(peer);
			expect(shapes.find((item) => item.id === named)!.transform[4]).toBe(6.5);
		}
	});
});
