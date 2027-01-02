import { afterEach, expect, it } from 'vitest';
import { insertPicture } from './insert';
import { LOCAL_PICTURE } from './object-sharing';
import { createTestContext } from './test-support';

afterEach(() => document.body.replaceChildren());

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(c) => c.charCodeAt(0),
);
const BMP = Uint8Array.of(0x42, 0x4d, 1, 2, 3, 4);

const file = (bytes: Uint8Array, type: string, name: string) =>
	new File([bytes.slice().buffer], name, { type });

it('says when an inserted picture stays on this device while shared', async () => {
	const ctx = createTestContext();
	await insertPicture(ctx, file(BMP, 'image/bmp', 'local.bmp'));
	expect(ctx.toasts).toEqual([]);
	ctx.isCollaborating = () => true;
	await insertPicture(ctx, file(PNG, 'image/png', 'shared.png'));
	expect(ctx.toasts).toEqual([]);
	await insertPicture(ctx, file(BMP, 'image/bmp', 'local.bmp'));
	expect(ctx.toasts).toEqual([{ message: LOCAL_PICTURE, kind: 'warning' }]);
	expect(ctx.workbook()?.sheets[0]?.drawings.filter((d) => d.kind === 'image')).toHaveLength(3);
});
