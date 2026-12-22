import { describe, expect, it } from 'vitest';
import type { Block, Paragraph, Table } from '../model';
import { readRtf } from './rtf';
import { loadDocument } from './index';

const encode = (rtf: string) => new TextEncoder().encode(rtf);
const load = async (rtf: string) => (await loadDocument(encode(rtf))).model;
const text = (block: Block | undefined) =>
	block?.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : undefined;

const REVISED = String.raw`{\rtf1\ansi{\*\revtbl{Unknown;}{Ada;}{Bob;}}
Kept {\revised\revauth1\revdttm-1893318816 added }{\deleted\revauthdel2 removed }{\revised0 plain}\par
{\revised\revauth1 new paragraph\par}
{\mvf\mvauth2 from}{\mvt\mvauth2 to}\par}`;

describe('RTF tracked changes', () => {
	it('reads insertions, deletions and moves with their authors', async () => {
		const model = await load(REVISED);
		const [first, second, third] = model.blocks as Paragraph[];
		expect(
			first!.runs
				.filter((run) => run.text)
				.map(({ text, revision }) => [text, revision?.kind, revision?.author]),
		).toEqual([
			['Kept ', undefined, undefined],
			['added ', 'insert', 'Ada'],
			['removed ', 'delete', 'Bob'],
			['plain', undefined, undefined],
		]);
		expect(first!.markRevision).toBeUndefined();
		expect(second!.markRevision).toMatchObject({ kind: 'insert', author: 'Ada' });
		expect(third!.runs.filter((run) => run.text).map((run) => run.revision?.kind)).toEqual([
			'delete',
			'insert',
		]);
		const ids = [first!, second!, third!].flatMap((p) =>
			p.runs.flatMap((r) => r.revision?.id ?? []),
		);
		expect(new Set(ids).size).toBe(ids.length);
	});

	it('takes a pasted fragment as if its changes were accepted', async () => {
		const { model } = await readRtf(encode(REVISED), undefined, true);
		expect(model.blocks.map(text)).toEqual(['Kept added plain', 'new paragraph', 'to']);
		expect(JSON.stringify(model.blocks)).not.toContain('revision');
	});
});

describe('RTF changes beside text', () => {
	const PICTURE = String.raw`{\pict\pngblip\picwgoal300\pichgoal300 89504e47}`;

	it('marks a deleted picture, and drops it from a fragment', async () => {
		const source = String.raw`{\rtf1\ansi a{\deleted ${PICTURE}}\par}`;
		const { model } = await readRtf(encode(source), undefined, false);
		const picture = (model.blocks[0] as Paragraph).runs.find((run) => run.image);
		expect(picture?.revision?.kind).toBe('delete');
		const embedded = await readRtf(encode(source), undefined, true, { onParagraph: () => {} });
		expect((embedded.model.blocks[0] as Paragraph).runs.some((run) => run.image)).toBe(false);
	});

	it('joins the paragraphs of a deleted mark in a fragment', async () => {
		const source = String.raw`{\rtf1\ansi one {\deleted\par}two\par}`;
		const { model } = await readRtf(encode(source), undefined, true);
		expect(model.blocks.map(text)).toEqual(['one two']);
	});
});

describe('RTF bookmarks', () => {
	it('ends one whose end follows the last paragraph mark', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi {\*\bkmkstart All}one\par two\par{\*\bkmkend All}}`,
		);
		const [one, two] = model.blocks as Paragraph[];
		expect(one!.bookmarks).toEqual(['All']);
		expect(two!.bookmarkAnchors?.anchors).toEqual([{ name: 'All', edge: 'end', offset: 3 }]);
	});

	it('keeps the ranges fields refer to, also across paragraphs', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi One {\*\bkmkstart Price}{\b 42}{\*\bkmkend Price} net\par
{\*\bkmkstart Span}Two\par Three{\*\bkmkend Span}\par
See {\field{\*\fldinst REF Price}{\fldrslt 42}}\par}`,
		);
		const [one, two, three] = model.blocks as Paragraph[];
		expect(one!.bookmarks).toEqual(['Price']);
		expect(one!.bookmarkAnchors?.anchors).toEqual([
			{ name: 'Price', edge: 'start', offset: 4 },
			{ name: 'Price', edge: 'end', offset: 6 },
		]);
		expect(two!.bookmarks).toEqual(['Span']);
		expect(three!.bookmarkAnchors?.anchors).toEqual([{ name: 'Span', edge: 'end', offset: 5 }]);
	});

	it('drops one that never ends, is repeated or has no usable name', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi {\*\bkmkstart Open}a{\*\bkmkstart 1 x}b{\*\bkmkend 1 x}{\*\bkmkend Never}
{\*\bkmkstart A}c{\*\bkmkend A}{\*\bkmkstart a}d{\*\bkmkend a}\par}`,
		);
		expect((model.blocks[0] as Paragraph).bookmarks).toEqual(['A']);
	});
});

describe('RTF table formatting', () => {
	const ROW = String.raw`\trowd\trqc\trhdr\trkeep\trrh-480\trbrdrt\brdrdb\brdrw30\brdrcf1
\clbrdrb\brdrs\brdrw10\brdrcf2\clcbpat2\cellx2000\clcbpat1\clcfpat2\clshdng2500\cellx4000`;
	const HEAD = String.raw`{\rtf1\ansi{\colortbl;\red255\green0\blue0;\red0\green0\blue255;}`;

	function check(source: Table) {
		// Loading writes some colours in capitals: they are the same colours.
		const table = JSON.parse(
			JSON.stringify(source).replace(/#[0-9A-F]{6}/g, (color) => color.toLowerCase()),
		) as Table;
		expect(table).toMatchObject({
			alignment: 'center',
			borders: { top: { style: 'double', sizeEighthPoints: 12, color: '#ff0000' } },
		});
		expect(table.rowProperties?.[0]).toMatchObject({
			header: true,
			cantSplit: true,
			heightTwips: 480,
			heightRule: 'exact',
		});
		const [first, second] = table.rows[0]!;
		expect(first!.borders).toEqual({
			bottom: { style: 'single', sizeEighthPoints: 4, color: '#0000ff' },
		});
		expect(first!.shadingFill).toBe('#0000ff');
		expect(second!.shadingFill).toBe('#ff0000');
		expect(second!.percentageShading).toEqual({ pattern: 'pct25', color: '#0000ff' });
	}

	it('reads borders, shading and row properties', async () => {
		const model = await load(
			String.raw`${HEAD}\pard${ROW}\intbl A\cell B\cell\row\pard\brdrb\brdrs\brdrw10 After\par}`,
		);
		check(model.blocks[0] as Table);
		expect(text(model.blocks[1])).toBe('After');
	});

	it('reads them for a nested table, whose properties follow its cells', async () => {
		const { model } = await readRtf(
			encode(
				String.raw`${HEAD}\pard\trowd\cellx8000\intbl Outer\par
\pard\intbl\itap2 A\nestcell B\nestcell{\*\nesttableprops${ROW}\nestrow}\pard\intbl\cell\row\pard End\par}`,
			),
			undefined,
			false,
		);
		const outer = (model.blocks[0] as Table).rows[0]![0]!;
		check(outer.sourceBlocks!.find((block): block is Table => block.type === 'table')!);
	});
});
