import { buildCompoundFile, type CompoundFileNode } from '@christophervr/ole2/ole2-tree-write';
import { encodeBase64 } from '../../../digest/base64';
import { encodePng } from '../../../drawingml/raster-encode';
import {
	decompressRtf,
	EmailLimitError,
	exportEmailHtml,
	parseEml,
	parseMsg,
} from '../../../email/index';
import { EmailBudget } from '../../../email/limits';
import type { SecurityCase } from '../case';

const limitCode = (run: () => unknown) => {
	try {
		run();
		return { code: 'none' };
	} catch (error) {
		return { code: error instanceof EmailLimitError ? error.code : String(error) };
	}
};

/** `levels` multiparts, each holding the next: unbounded, the reader recursed once per level. */
function nestedMultipart(levels: number): Uint8Array {
	const open: string[] = [];
	const close: string[] = [];
	for (let level = 0; level < levels; level++) {
		open.push(`Content-Type: multipart/mixed; boundary="b${level}"\r\n\r\n--b${level}\r\n`);
		close.push(`\r\n--b${level}--`);
	}
	const body = `Subject: deep\r\n${open.join('')}Content-Type: text/plain\r\n\r\nx${close.reverse().join('')}`;
	return new TextEncoder().encode(body);
}

/** A .msg whose attachment storages outnumber the attachment limit. */
function manyMsgAttachments(count: number): Uint8Array {
	const header = new Uint8Array(32);
	const nodes: CompoundFileNode[] = [{ path: ['__properties_version1.0'], data: header }];
	for (let index = 0; index < count; index++)
		nodes.push({
			path: [
				`__attach_version1.0_#${index.toString(16).padStart(8, '0')}`,
				'__properties_version1.0',
			],
			data: new Uint8Array(8),
		});
	return buildCompoundFile(nodes);
}

// Mail is untrusted input whose structure nests and repeats without bound: multiparts in
// multiparts, attached messages in attached messages, thousands of parts, and compressed RTF
// that declares its own output size. Each is refused at a fixed limit before the work it bounds.
export const cases: readonly SecurityCase[] = [
	{
		name: 'MIME multiparts nested thousands deep are refused at the depth limit',
		limits: { ms: 3_000, heapMb: 256 },
		run: () => limitCode(() => parseEml(nestedMultipart(50_000))),
		expected: { code: 'depth' },
	},
	{
		name: 'a .msg with more attachment storages than the limit is refused',
		limits: { ms: 5_000, heapMb: 256 },
		run: () => limitCode(() => parseMsg(manyMsgAttachments(600))),
		expected: { code: 'attachments' },
	},
	{
		name: 'compressed RTF declaring a 4 GB body is refused before allocating it',
		limits: { ms: 1_000, heapMb: 128 },
		run() {
			const input = new Uint8Array(32);
			const view = new DataView(input.buffer);
			view.setUint32(0, 28, true);
			view.setUint32(4, 0xffffffff, true);
			view.setUint32(8, 0x75465a4c, true);
			return limitCode(() => decompressRtf(input, new EmailBudget()));
		},
		expected: { code: 'rtf-size' },
	},
	{
		name: 'email HTML uses its inline picture allowance before embedding another image',
		limits: { ms: 1_000, heapMb: 64 },
		async run() {
			const bytes = encodePng(1, 1, Uint8Array.of(255, 255, 255));
			const result = await exportEmailHtml(
				{
					format: 'eml',
					subject: 'Pictures',
					to: [],
					cc: [],
					bcc: [],
					headers: [],
					body: { html: '<img src="cid:pic@x"><img src="cid:pic@x" alt="second picture">' },
					attachments: [
						{ name: 'pic.png', mimeType: 'image/png', bytes, contentId: 'pic@x', inline: true },
					],
					warnings: [],
				},
				{ maxInlinePictureBytes: 'data:image/png;base64,'.length + encodeBase64(bytes).length },
			);
			return {
				images: (result.html.match(/<img /g) ?? []).length,
				fallback: result.html.includes('[second picture]'),
				omitted: result.report.omitted.map(({ kind }) => kind),
			};
		},
		expected: { images: 1, fallback: true, omitted: ['picture-budget'] },
	},
];
