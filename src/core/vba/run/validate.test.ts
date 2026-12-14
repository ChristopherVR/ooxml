import { describe, expect, it } from 'vitest';
import { VbaHostError, VbaHostObjects } from './host-objects';
import { DEFAULT_VBA_RUN_LIMITS } from './protocol';
import { parsePageMessage, parseWorkerMessage } from './validate';
import { VbaProtocolError } from './wire';

const load = (extra: Record<string, unknown> = {}) => ({
	type: 'load',
	id: 1,
	modules: [{ name: 'Module1', kind: 'standard', source: 'Sub A()\r\nEnd Sub\r\n' }],
	classes: [],
	globals: [],
	documentObjects: [],
	constants: {},
	projectName: 'VBAProject',
	limits: DEFAULT_VBA_RUN_LIMITS,
	...extra,
});

describe('parsePageMessage', () => {
	it('accepts a well-formed load and run', () => {
		expect(parsePageMessage(load()).type).toBe('load');
		expect(
			parsePageMessage({ type: 'run', id: 2, procedure: 'Module1.A', args: [{ t: 'long', v: 1 }] }),
		).toEqual({
			type: 'run',
			id: 2,
			procedure: 'Module1.A',
			args: [{ t: 'long', v: 1 }],
		});
	});

	it.each([
		['not an object', 'load'],
		['unknown type', { type: 'eval', code: '1' }],
		['bad id', { type: 'run', id: -1, procedure: 'A', args: [] }],
		['bad procedure name', { type: 'run', id: 1, procedure: 'A.B.C', args: [] }],
		['script in a name', { type: 'run', id: 1, procedure: 'A()', args: [] }],
		[
			'out-of-range integer',
			{ type: 'run', id: 1, procedure: 'A', args: [{ t: 'integer', v: 40000 }] },
		],
		[
			'unknown value tag',
			{ type: 'run', id: 1, procedure: 'A', args: [{ t: 'function', v: 'x' }] },
		],
		[
			'too many arguments',
			{ type: 'run', id: 1, procedure: 'A', args: Array(65).fill({ t: 'empty' }) },
		],
		['unknown module kind', load({ modules: [{ name: 'M', kind: 'macro', source: '' }] })],
		['missing limit', load({ limits: { maxSteps: 1 } })],
		['non-finite constant', load({ constants: { x: Number.NaN } })],
		[
			'oversized module',
			load({ modules: [{ name: 'M', kind: 'standard', source: 'x'.repeat(2 * 1024 * 1024 + 1) }] }),
		],
		[
			'reply with a bad error',
			{ type: 'reply', call: 1, ok: false, error: { number: 'x', description: '' } },
		],
	])('refuses %s', (_label, message) => {
		expect(() => parsePageMessage(message)).toThrow(VbaProtocolError);
	});

	it('checks an unmatched byte in a binary VBA string', () => {
		const message = (tailByte: unknown) => ({
			type: 'run',
			id: 1,
			procedure: 'Test',
			args: [{ t: 'string', v: 'A', tailByte }],
		});
		for (const byte of [0, 255]) expect(parsePageMessage(message(byte))).toEqual(message(byte));
		for (const invalid of [-1, 256, 0.5, '1', null])
			expect(() => parsePageMessage(message(invalid))).toThrow(VbaProtocolError);
	});

	it('bounds array nesting and size', () => {
		let deep: unknown = { t: 'empty' };
		for (let i = 0; i < 10; i++) deep = { t: 'array', bounds: [[0, 0]], items: [deep] };
		expect(() => parsePageMessage({ type: 'run', id: 1, procedure: 'A', args: [deep] })).toThrow(
			VbaProtocolError,
		);
		const mismatched = { t: 'array', bounds: [[0, 5]], items: [{ t: 'empty' }] };
		expect(() =>
			parsePageMessage({ type: 'run', id: 1, procedure: 'A', args: [mismatched] }),
		).toThrow(VbaProtocolError);
	});
});

describe('parseWorkerMessage', () => {
	it('accepts host, ui and result messages', () => {
		expect(
			parseWorkerMessage({
				type: 'host',
				call: 1,
				object: 'o1',
				op: 'get',
				member: 'Name',
				args: [],
			}).type,
		).toBe('host');
		expect(
			parseWorkerMessage({
				type: 'ui',
				call: 2,
				kind: 'msgbox',
				prompt: 'p',
				title: 't',
				buttons: 4,
			}).type,
		).toBe('ui');
		expect(
			parseWorkerMessage({ type: 'result', id: 3, result: { status: 'completed', ok: true } }).type,
		).toBe('result');
	});

	it.each([
		[
			'unknown operation',
			{ type: 'host', call: 1, object: 'o1', op: 'delete', member: 'Name', args: [] },
		],
		[
			'bad object id',
			{ type: 'host', call: 1, object: '../x', op: 'get', member: 'Name', args: [] },
		],
		['unknown status', { type: 'result', id: 1, result: { status: 'done', ok: true } }],
		['huge debug text', { type: 'debug', text: 'x'.repeat(70_000) }],
		['unknown ui kind', { type: 'ui', call: 1, kind: 'file', prompt: '', title: '' }],
	])('refuses %s', (_label, message) => {
		expect(() => parseWorkerMessage(message)).toThrow(VbaProtocolError);
	});
});

describe('VbaHostObjects', () => {
	const make = () => {
		const objects = new VbaHostObjects(2);
		objects.defineClass({
			name: 'Item',
			defaultMember: 'Value',
			members: [
				{ name: 'Value', get: true },
				{ name: 'Count', get: true, params: [] },
			],
		});
		return objects;
	};

	it('checks requests against the class surface', async () => {
		const objects = make();
		const item = objects.add('Item', { get: () => ({ t: 'long', v: 7 }), let: () => undefined });
		const id = item.id!;
		await expect(
			objects.dispatch({ object: id, op: 'get', member: '', args: [] }),
		).resolves.toEqual({ t: 'long', v: 7 });
		await expect(
			objects.dispatch({ object: id, op: 'get', member: 'value', args: [] }),
		).resolves.toEqual({ t: 'long', v: 7 });
		await expect(
			objects.dispatch({ object: id, op: 'get', member: 'Secret', args: [] }),
		).rejects.toMatchObject({ number: 438 });
		await expect(
			objects.dispatch({
				object: id,
				op: 'let',
				member: 'Value',
				args: [],
				value: { t: 'long', v: 1 },
			}),
		).rejects.toMatchObject({ number: 383 });
		await expect(
			objects.dispatch({ object: id, op: 'get', member: 'Count', args: [{ t: 'empty' }] }),
		).rejects.toMatchObject({ number: 450 });
		await expect(
			objects.dispatch({ object: id, op: 'enumerate', member: '', args: [] }),
		).rejects.toMatchObject({ number: 438 });
		await expect(
			objects.dispatch({ object: 'o99', op: 'get', member: 'Value', args: [] }),
		).rejects.toBeInstanceOf(VbaHostError);
	});

	it('refuses objects a handler never added, and bounds the table', async () => {
		const objects = make();
		const item = objects.add('Item', { get: () => ({ t: 'object', id: 'o42', class: 'Item' }) });
		await expect(
			objects.dispatch({ object: item.id!, op: 'get', member: 'Value', args: [] }),
		).rejects.toMatchObject({ number: 424 });
		objects.add('Item', {});
		expect(() => objects.add('Item', {})).toThrow(VbaHostError);
		expect(() => objects.add('Missing', {})).toThrow(VbaProtocolError);
	});

	it('releases the objects added after the mark', () => {
		const objects = make();
		const kept = objects.add('Item', {});
		objects.mark();
		const dropped = objects.add('Item', {});
		objects.release();
		expect(objects.has(kept.id!)).toBe(true);
		expect(objects.has(dropped.id!)).toBe(false);
	});
});
