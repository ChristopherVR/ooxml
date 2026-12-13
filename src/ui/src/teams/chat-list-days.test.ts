import { afterEach, beforeAll, expect, it } from 'vitest';
import { dayLabel } from './base';
import { defineChatList, type ChatMessage, OfficeUiChatList } from './chat-list';

beforeAll(() => defineChatList());
afterEach(() => document.body.replaceChildren());

const message = (id: string, ts: number, extra: Partial<ChatMessage> = {}): ChatMessage => ({
	id,
	authorId: 'dispatch',
	authorName: 'Dispatch',
	text: 'Update ' + id,
	ts,
	...extra,
});

async function conversation(messages: ChatMessage[]): Promise<ShadowRoot> {
	const element = new OfficeUiChatList();
	element.messages = messages;
	document.body.append(element);
	await element.updateComplete;
	if (!element.shadowRoot) throw new Error('Chat list failed to render');
	return element.shadowRoot;
}

const separators = (root: ShadowRoot) =>
	[...root.querySelectorAll('.day')].map((row) => row.textContent);

const groups = (root: ShadowRoot) =>
	[...root.querySelectorAll('article')].map((row) => row.dataset.grouped);

it('separates messages across local midnight even within the grouping window', async () => {
	const end = new Date(2022, 8, 4, 23, 59).getTime();
	const next = new Date(2022, 8, 5, 0, 0).getTime();
	const root = await conversation([
		message('1', end),
		message('2', next),
		message('3', next + 500),
	]);
	expect(separators(root)).toEqual([dayLabel(end), dayLabel(next)]);
	expect(groups(root)).toEqual(['false', 'false', 'true']);
});

it('keeps the separator and resets grouping after a system notice on the same day', async () => {
	const ts = new Date(2022, 8, 4, 9).getTime();
	const root = await conversation([
		message('1', ts),
		message('2', ts + 500, { system: true, text: 'Nina joined' }),
		message('3', ts + 800),
		message('4', ts + 900, { replyTo: '1' }),
	]);
	expect(separators(root)).toEqual([dayLabel(ts), dayLabel(ts)]);
	expect(groups(root)).toEqual(['false', 'false', 'false']);
	expect(root.querySelector('.system')?.textContent).toBe('Nina joined');
	expect(root.querySelector('blockquote')?.textContent).toContain('Update 1');
});
