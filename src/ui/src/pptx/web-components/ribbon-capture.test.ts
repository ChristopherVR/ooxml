// @vitest-environment jsdom
/** Insert > Screenshot: the browser's picker needs a click that is not long ago. */
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { confirmDialog } from '../../dialog/message-dialogs';
import { captureScreenshot } from '../../form/display-clipping';
import { pickScreenshot } from './ribbon-capture';

vi.mock('../../dialog/message-dialogs', () => ({ confirmDialog: vi.fn() }));
vi.mock('../../form/display-clipping', () => ({ captureScreenshot: vi.fn() }));

const setActive = (isActive: boolean) =>
	Object.defineProperty(navigator, 'userActivation', { configurable: true, value: { isActive } });

beforeEach(() => {
	vi.mocked(captureScreenshot).mockResolvedValue({
		...{ width: 1000, height: 500 },
		toDataURL: () => 'data:image/png;base64,shot',
	} as HTMLCanvasElement);
});
afterEach(() => {
	Reflect.deleteProperty(navigator, 'userActivation');
	vi.clearAllMocks();
});

const pick = () =>
	pickScreenshot(
		document.createElement('div'),
		{ width: 500, height: 500 },
		false,
		(_key, fallback) => fallback,
	);

it('opens the picker at once after a click', async () => {
	setActive(true);
	expect(await pick()).toMatchObject({ name: 'Screenshot', width: 500, height: 250, y: 125 });
	expect(confirmDialog).not.toHaveBeenCalled();
});

it('asks for another click when loading took too long', async () => {
	setActive(false);
	vi.mocked(confirmDialog).mockResolvedValueOnce(false);
	expect(await pick()).toBeUndefined();
	expect(captureScreenshot).not.toHaveBeenCalled();
	vi.mocked(confirmDialog).mockResolvedValueOnce(true);
	expect(await pick()).toMatchObject({ name: 'Screenshot' });
	expect(confirmDialog).toHaveBeenLastCalledWith(
		expect.objectContaining({ title: 'Screenshot', confirmLabel: 'Insert' }),
	);
});
