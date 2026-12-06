import { buildCompoundFile, listCompoundFile } from '@christophervr/ole2';
import {
	compressVbaContainer,
	createVbaModule,
	createVbaProject,
	decompressVbaContainer,
	writeVbaProject,
} from '@christophervr/ole2/vba';

import { readVbaProjectBin } from '../../../vba/index';
import type { SecurityCase } from '../case';

/** A small project with one standard module, then `edit` applied to its streams by path. */
function project(edit: (streams: Map<string, Uint8Array>) => void): Uint8Array {
	const created = createVbaProject({ host: 'excel' });
	created.modules.push(
		createVbaModule({ kind: 'procedural', name: 'Module1', code: 'Sub A()\nEnd Sub' }),
	);
	const { nodes, options } = listCompoundFile(writeVbaProject(created));
	const streams = new Map(
		nodes.flatMap((node) => (node.data ? [[node.path.join('/'), node.data] as const] : [])),
	);
	edit(streams);
	return buildCompoundFile(
		nodes.map((node) => {
			const data = streams.get(node.path.join('/'));
			return data ? { ...node, data } : node;
		}),
		options,
	);
}

/**
 * [MS-OVBA] 2.4.1 compressed chunks that each expand to 4,096 bytes from 6: a literal, then one
 * copy token repeating it 4,095 times.
 */
function compressionBomb(chunks: number): Uint8Array {
	const chunk = [0x03, 0xb0, 0x02, 0x41, 0xfc, 0x0f];
	const out = new Uint8Array(1 + chunk.length * chunks);
	out[0] = 0x01;
	for (let i = 0; i < chunks; i++) out.set(chunk, 1 + i * chunk.length);
	return out;
}

/** Index of `pattern` in `bytes`. */
function find(bytes: Uint8Array, pattern: readonly number[]): number {
	outer: for (let i = 0; i + pattern.length <= bytes.length; i++) {
		for (let j = 0; j < pattern.length; j++) if (bytes[i + j] !== pattern[j]) continue outer;
		return i;
	}
	throw new Error('pattern not found');
}

/** Rewrites the decompressed dir stream. */
function editDir(streams: Map<string, Uint8Array>, edit: (dir: Uint8Array) => Uint8Array): void {
	const dir = decompressVbaContainer(streams.get('VBA/dir')!);
	streams.set('VBA/dir', compressVbaContainer(edit(dir)));
}

function observe(bytes: Uint8Array): unknown {
	const read = readVbaProjectBin(bytes, { host: 'excel' });
	return read.status === 'unreadable'
		? { status: read.status, reason: read.reason }
		: { status: read.status };
}

const NAME = [...'VBAProject'].map((c) => c.charCodeAt(0));

export const cases: readonly SecurityCase[] = [
	{
		name: 'a VBA module that decompresses past the stream limit is refused while it expands',
		limits: { ms: 4_000, heapMb: 160 },
		run() {
			// 1.2 MB of chunks that expand to 820 MB.
			const bytes = project((streams) => streams.set('VBA/Module1', compressionBomb(200_000)));
			return observe(bytes);
		},
		expected: { status: 'unreadable', reason: 'limit-exceeded' },
	},
	{
		name: 'a VBA dir record over the record limit is refused before it is decoded',
		limits: { ms: 4_000, heapMb: 160 },
		run() {
			const bytes = project((streams) =>
				editDir(streams, (dir) => {
					// PROJECTNAME (0x0004) with a 2 MiB name in place of `VBAProject`.
					const at = find(dir, [0x04, 0x00, NAME.length, 0x00, 0x00, 0x00, ...NAME]);
					const size = 2 * 1024 * 1024;
					const record = new Uint8Array(6 + size).fill(0x41);
					record.set([0x04, 0x00, size & 0xff, (size >> 8) & 0xff, (size >> 16) & 0xff, 0x00]);
					const out = new Uint8Array(dir.length - 6 - NAME.length + record.length);
					out.set(dir.subarray(0, at));
					out.set(record, at);
					out.set(dir.subarray(at + 6 + NAME.length), at + record.length);
					return out;
				}),
			);
			return observe(bytes);
		},
		expected: { status: 'unreadable', reason: 'limit-exceeded' },
	},
	{
		name: 'a VBA dir stream declaring more modules than the limit is refused before they are read',
		limits: { ms: 4_000, heapMb: 160 },
		run() {
			const bytes = project((streams) =>
				editDir(streams, (dir) => {
					// PROJECTMODULES (0x000F, size 2) then PROJECTCOOKIE (0x0013): the count says 65,535.
					const at = find(dir, [0x0f, 0x00, 0x02, 0x00, 0x00, 0x00]);
					const out = dir.slice();
					out[at + 6] = 0xff;
					out[at + 7] = 0xff;
					return out;
				}),
			);
			return observe(bytes);
		},
		expected: { status: 'unreadable', reason: 'limit-exceeded' },
	},
];
