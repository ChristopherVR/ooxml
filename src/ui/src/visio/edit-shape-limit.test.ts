import { expect, it, vi } from 'vitest';
import { parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import { editSizeLimit, isEditLimit } from 'ooxml-core/visio/ui';
import { fixture, rectangle, shape } from '../../../core/visio/test-fixtures';
import { createEditWorkerHandler } from './edit-worker';
import {
	editedDocument,
	EDIT_TOO_LARGE,
	isEditTooLarge,
	limitEditedShapes,
} from './edit-shape-limit';

it('opens a drawing read-only when one page has more shapes than can be edited', async () => {
	const group = shape(
		'1',
		`${rectangle}<Shapes>${shape('2')}${shape('3')}</Shapes>`,
		'Type="Group"',
	);
	const document = await parseVsdx(
		await fixture({
			pages: [
				{ id: '0', contents: `<Shapes>${shape('1')}${shape('2')}</Shapes>` },
				{ id: '4', contents: `<Shapes>${group}${shape('5')}</Shapes>` },
			],
		}),
	);
	// The second page has four shapes with those of its group; the pages are not added up.
	expect(limitEditedShapes(document, 4)).toBe(document);
	const limited = limitEditedShapes(document, 3);
	expect(editSizeLimit(limited)).toBe(
		'This drawing is too large to edit here: a page has 4 shapes, more than the 3 that can be edited.',
	);
	expect(editSizeLimit(document)).toBeUndefined();
	expect(limitEditedShapes(limited, 1)).toBe(limited);
});

it('refuses the edit that would make a drawing too large to edit, whichever the limit', async () => {
	const document = await parseVsdx(
		await fixture({
			pages: [{ id: '0', contents: `<Shapes>${shape('1')}${shape('2')}</Shapes>` }],
		}),
	);
	expect(editedDocument(document, 2)).toBe(document);
	const refusal = (run: () => unknown) => {
		try {
			run();
		} catch (error) {
			return error as Error & { code: string };
		}
		throw new Error('not refused');
	};
	const shapes = refusal(() => editedDocument(document, 1));
	expect(shapes.message).toContain('more than the 1 shapes that can be edited here');
	// Cells and memory are the core's limits: the read of the result reports them.
	const message = 'This drawing is too large to edit here: an edit would need more than 1 MB.';
	const cells = refusal(() =>
		editedDocument({
			...document,
			diagnostics: [{ code: 'edit-size-limit', severity: 'info', message }],
		}),
	);
	expect(cells.message).toBe(EDIT_TOO_LARGE);
	for (const error of [shapes, cells]) {
		expect(isEditLimit(error)).toBe(true);
		expect(isEditTooLarge(error.message)).toBe(true);
	}
});

it('answers the edit that takes a page past its shapes with a refusal', async () => {
	const worker = { postMessage: vi.fn() };
	const handle = createEditWorkerHandler(worker as unknown as DedicatedWorkerGlobalScope);
	const shapes = Array.from({ length: 19_999 }, (_, at) => shape(String(at + 1), '')).join('');
	const full = await fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes}</Shapes>` }] });
	const edit = async (edits: VisioEdit[]) => {
		await handle({ kind: 'edit', bytes: Uint8Array.from(full).buffer, edits });
		return worker.postMessage.mock.lastCall?.[0];
	};
	const box = { type: 'create-rectangle', pageId: '0', x: 2, y: 3, width: 1, height: 1 } as const;
	const first: VisioEdit = { ...box, shapeId: '30000' };
	const last = await edit([first]);
	expect(last).toMatchObject({ ok: true });
	expect(editSizeLimit(last.document)).toBeUndefined();
	// Several at once, as a paste or a drop of several shapes sends them.
	const refused = await edit([first, { ...box, shapeId: '30001' }]);
	expect(refused).toMatchObject({ ok: false, code: 'LIMIT_EDIT_SIZE' });
	expect(refused.message).toContain('more than the 20000 shapes that can be edited here');
}, 60_000);
