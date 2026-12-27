import { crc32 } from 'ooxml-core/digest';
import type { PendingMediaPart } from 'ooxml-core/docx';
import { Fragment, Slice } from 'prosemirror-model';
import { expect, it, vi } from 'vitest';
import type { InsertControllerHost } from './insert-controller';
import { keepFiles, withFiles } from './object-copy';
import { schema } from './schema';

const PREVIEW = Uint8Array.of(1, 2, 3);
const FILE = Uint8Array.of(4, 5, 6);
const PICTURE = 'word/media/one.png';
const PAYLOAD = JSON.stringify({
	kind: 'officePackage',
	partName: 'word/embeddings/one.xlsx',
	progId: 'Excel.Sheet.12',
	showContent: true,
});
const MARK = `#${crc32(PREVIEW) >>> 0}-${PREVIEW.length}`;

const host = (parts: Record<string, Uint8Array>) =>
	({
		mediaBytes: (name: string) => parts[name],
		newMediaPartName: () => 'word/media/two.png',
	}) as unknown as InsertControllerHost;

const slice = (attrs: object) =>
	new Slice(
		Fragment.from(
			schema.node('paragraph', null, [
				schema.nodes.image!.create({ partName: PICTURE, contentType: 'image/png', ...attrs }),
			]),
		),
		0,
		0,
	);
const payloadOf = (pasted: Slice) => pasted.content.firstChild?.firstChild?.attrs.payload;

it('gives a pasted object its file again', async () => {
	const [source, other] = [{}, {}];
	const from = host({ [PICTURE]: PREVIEW, 'word/embeddings/one.xlsx': FILE });
	const staged: [string, PendingMediaPart][] = [];
	const stage = (name: string, part: PendingMediaPart) => void staged.push([name, part]);
	keepFiles(slice({ payload: PAYLOAD }), source, from);

	// The clipboard has the picture and its mark, and no name of the file.
	const copied = slice({ relId: `rId1${MARK}` });
	expect(payloadOf(withFiles(copied, source, from, stage))).toBe(PAYLOAD);
	expect(staged).toEqual([]);

	// Another document of the page gets the file under a name of its own.
	const paste = () => payloadOf(withFiles(copied, other, host({}), stage));
	const payload = await vi.waitFor(() => {
		const value = paste();
		expect(value).toBeTruthy();
		return value;
	});
	expect(JSON.parse(payload)).toEqual({
		...JSON.parse(PAYLOAD),
		partName: 'word/embeddings/two.xlsx',
	});
	expect(staged[0]?.[0]).toBe('word/embeddings/two.xlsx');
	expect(staged[0]?.[1].bytes).toEqual(FILE);
});

it('takes no file for a picture that it did not copy', () => {
	const source = {};
	const from = host({ [PICTURE]: PREVIEW, 'word/embeddings/one.xlsx': FILE });
	keepFiles(slice({ payload: PAYLOAD }), source, from);
	const paste = (attrs: object) => payloadOf(withFiles(slice(attrs), source, from, () => {}));
	expect(paste({ relId: 'rId1' })).toBeFalsy();
	expect(paste({ relId: 'rId1#1-3' })).toBeFalsy();
	expect(paste({ relId: `rId1${MARK}`, partName: 'word/media/three.png' })).toBeFalsy();
	expect(paste({ relId: `rId1${MARK}` })).toBe(PAYLOAD);
});
