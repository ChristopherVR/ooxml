// Builds small Outlook .msg files for tests with ole2's compound-file writer, following
// [MS-OXMSG] 2.1-2.4 (property streams, recipient and attachment storages, embedded messages).

import { buildCompoundFile, type CompoundFileNode } from '@christophervr/ole2/ole2-tree-write';
import { rtfCompressedCrc } from '../rtf-compressed';

export type MsgProp =
	| { id: number; unicode: string }
	| { id: number; string8: Uint8Array }
	| { id: number; binary: Uint8Array }
	| { id: number; int: number }
	| { id: number; bool: boolean }
	| { id: number; time: Date };

export interface MsgSpec {
	props: MsgProp[];
	recipients?: MsgProp[][];
	/** `ole` gives the attachment's OLE object storage one stream. */
	attachments?: { props: MsgProp[]; embedded?: MsgSpec; ole?: Uint8Array }[];
	/** Named properties (top level only): the set's GUID as stored, the id in it, the property id. */
	names?: readonly (readonly [set: string, lid: number, id: number])[];
}

/** PSETID_Appointment and PSETID_Meeting as a file stores them. */
export const APPOINTMENT_SET = '0220060000000000c000000000000046';
export const MEETING_SET = '90dad86e0b451b1098da00aa003f1305';

export const fromHex = (text: string): Uint8Array =>
	Uint8Array.from(text.match(/../g) ?? [], (pair) => parseInt(pair, 16));

const hex4 = (value: number) => value.toString(16).toUpperCase().padStart(4, '0');

function typeOf(prop: MsgProp): number {
	if ('unicode' in prop) return 0x001f;
	if ('string8' in prop) return 0x001e;
	if ('binary' in prop) return 0x0102;
	if ('int' in prop) return 0x0003;
	if ('bool' in prop) return 0x000b;
	return 0x0040;
}

function utf16(text: string): Uint8Array {
	const bytes = new Uint8Array((text.length + 1) * 2);
	for (let i = 0; i < text.length; i++) {
		bytes[i * 2] = text.charCodeAt(i) & 0xff;
		bytes[i * 2 + 1] = text.charCodeAt(i) >> 8;
	}
	return bytes;
}

function storage(
	path: string[],
	props: readonly MsgProp[],
	header: Uint8Array,
	nodes: CompoundFileNode[],
): void {
	const fixed = new Uint8Array(header.length + props.length * 16);
	fixed.set(header);
	const view = new DataView(fixed.buffer);
	props.forEach((prop, index) => {
		const at = header.length + index * 16;
		const type = typeOf(prop);
		view.setUint16(at, type, true);
		view.setUint16(at + 2, prop.id, true);
		view.setUint32(at + 4, 6, true);
		let data: Uint8Array | undefined;
		if ('unicode' in prop) data = utf16(prop.unicode);
		else if ('string8' in prop) data = prop.string8;
		else if ('binary' in prop) data = prop.binary;
		else if ('int' in prop) view.setInt32(at + 8, prop.int, true);
		else if ('bool' in prop) view.setUint16(at + 8, prop.bool ? 1 : 0, true);
		else {
			const ticks = BigInt(prop.time.getTime() + 11_644_473_600_000) * 10_000n;
			view.setBigUint64(at + 8, ticks, true);
		}
		if (data) {
			view.setUint32(at + 8, data.length, true);
			nodes.push({ path: [...path, `__substg1.0_${hex4(prop.id)}${hex4(type)}`], data });
		}
	});
	nodes.push({ path: [...path, '__properties_version1.0'], data: fixed });
}

function message(path: string[], spec: MsgSpec, headerSize: number, nodes: CompoundFileNode[]) {
	const recipients = spec.recipients ?? [];
	const attachments = spec.attachments ?? [];
	const header = new Uint8Array(headerSize);
	const view = new DataView(header.buffer);
	view.setUint32(8, recipients.length, true);
	view.setUint32(12, attachments.length, true);
	view.setUint32(16, recipients.length, true);
	view.setUint32(20, attachments.length, true);
	storage(path, spec.props, header, nodes);
	recipients.forEach((props, index) =>
		storage(
			[...path, `__recip_version1.0_#${index.toString(16).toUpperCase().padStart(8, '0')}`],
			props,
			new Uint8Array(8),
			nodes,
		),
	);
	attachments.forEach((attachment, index) => {
		const attachPath = [
			...path,
			`__attach_version1.0_#${index.toString(16).toUpperCase().padStart(8, '0')}`,
		];
		storage(attachPath, attachment.props, new Uint8Array(8), nodes);
		if (attachment.ole)
			nodes.push({
				path: [...attachPath, '__substg1.0_3701000D', 'CONTENTS'],
				data: attachment.ole,
			});
		if (attachment.embedded)
			message([...attachPath, '__substg1.0_3701000D'], attachment.embedded, 24, nodes);
	});
}

/** A .msg compound file for `spec`. */
export function buildMsg(spec: MsgSpec): Uint8Array {
	const nodes: CompoundFileNode[] = [];
	message([], spec, 32, nodes);
	if (spec.names) {
		const sets = [...new Set(spec.names.map(([set]) => set))];
		const entries = new Uint8Array(spec.names.length * 8);
		const view = new DataView(entries.buffer);
		spec.names.forEach(([set, lid, id], index) => {
			view.setUint32(index * 8, lid, true);
			view.setUint16(index * 8 + 4, (sets.indexOf(set) + 3) << 1, true);
			view.setUint16(index * 8 + 6, id - 0x8000, true);
		});
		const path = '__nameid_version1.0';
		nodes.push({ path: [path, '__substg1.0_00020102'], data: fromHex(sets.join('')) });
		nodes.push({ path: [path, '__substg1.0_00030102'], data: entries });
		nodes.push({ path: [path, '__substg1.0_00040102'], data: new Uint8Array() });
	}
	return buildCompoundFile(nodes);
}

/** [MS-OXRTFCP] compressed RTF using literals only (valid, if not small), with its CRC. */
export function compressRtfLiterals(rtf: string): Uint8Array {
	const raw = Uint8Array.from(rtf, (char) => char.charCodeAt(0) & 0xff);
	const end = (207 + raw.length) & 0xfff;
	const tokens: (number | 'end')[] = [...raw, 'end'];
	const data: number[] = [];
	for (let i = 0; i < tokens.length; i += 8) {
		const group = tokens.slice(i, i + 8);
		data.push(
			group.reduce<number>((bits, token, bit) => bits | (token === 'end' ? 1 << bit : 0), 0),
		);
		for (const token of group) {
			if (token === 'end') data.push(end >> 4, (end & 0xf) << 4);
			else data.push(token);
		}
	}
	const out = new Uint8Array(16 + data.length);
	out.set(data, 16);
	const view = new DataView(out.buffer);
	view.setUint32(0, out.length - 4, true);
	view.setUint32(4, raw.length, true);
	view.setUint32(8, 0x75465a4c, true);
	view.setUint32(12, rtfCompressedCrc(out, 16), true);
	return out;
}
