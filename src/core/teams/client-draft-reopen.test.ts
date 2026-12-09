import { expect, it, vi } from 'vitest';

import { createTeamsClient, type TeamsClient } from './index';

it('restores a file-bearing draft only for its owner and workspace without sending it', async () => {
	const data = new Map<string, string>();
	const storage = {
		getItem: (key: string) => data.get(key) ?? null,
		setItem: (key: string, value: string) => void data.set(key, value),
	};
	const workspaceId = 'draft-reopen-contract';
	const owner = 'draft-owner';
	const clients = new Set<TeamsClient>();
	const open = async (userId: string, room = workspaceId) => {
		const client = createTeamsClient({
			workspaceId: room,
			user: { id: userId, name: userId },
			storage,
			reminderCheckMs: 0,
		});
		clients.add(client);
		await vi.waitFor(
			() => {
				expect(client.workspace.session.canWrite()).toBe(true);
				expect(client.getState().selectedChannelId).toBe('general');
			},
			{ interval: 10, timeout: 5_000 },
		);
		return client;
	};

	try {
		const initial = await open(owner);
		const text = 'Unsent checklist';
		const file = new File(['Independent fixture'], 'checklist.txt', { type: 'text/plain' });
		initial.setDraft({ text, files: [file], missingFiles: [] });
		await vi.waitFor(() => expect(initial.getState().draft.files).toEqual([file]));
		initial.flushStorage();
		initial.destroy();
		clients.delete(initial);

		const restored = await open(owner);
		const peer = await open('different-user');
		const otherWorkspace = await open(owner, 'draft-other-workspace');
		expect(restored.getState().draft).toEqual({ text, files: [], missingFiles: [file.name] });
		for (const other of [peer, otherWorkspace]) {
			expect(other.getState().drafts).toEqual([]);
			expect(other.getState().messages).toEqual([]);
		}

		const notices: string[] = [];
		restored.on('notice', (message) => notices.push(message));
		await restored.send({ text });
		expect(notices).toEqual(['Reattach or discard the missing draft attachments before sending']);
		expect(restored.getState().draft).toEqual({ text, files: [], missingFiles: [file.name] });
		expect(restored.getState().messages).toEqual([]);
		expect(peer.getState().messages).toEqual([]);

		restored.setDraft({ text, files: [], missingFiles: [] });
		await restored.send({ text });
		await vi.waitFor(() =>
			expect(peer.getState().messages.map((message) => message.text)).toEqual([text]),
		);
		expect(restored.getState().drafts).toEqual([]);
		expect(otherWorkspace.getState().messages).toEqual([]);
	} finally {
		for (const client of clients) client.destroy();
	}
}, 20_000);
