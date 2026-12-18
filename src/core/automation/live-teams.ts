// The tools an assistant may use on a mounted Teams client: list the conversations, read recent
// messages, and draft a message that a person must send. There is no automatic mode by design:
// `review` is required, and nothing is posted until it resolves true, because a message goes out in
// the person's own name to other people. Beside `live.ts`, which does this for documents. New code.
import { z } from 'zod';
import type { TeamsClient } from '../teams/store';
import type { LiveToolCall, LiveToolResult } from './live';
import { UNTRUSTED_NOTE } from './tools/types';

/** A message an assistant wants to post, for the person it would be posted as. */
export interface LiveMessageProposal {
	target: string;
	tool: string;
	params: unknown;
	result: { channelId: string; channelName: string; text: string };
}

export interface LiveTeamsHostOptions {
	/** Shows the draft to the person; only `true` posts it. Required: there is no automatic mode. */
	review(proposal: LiveMessageProposal): boolean | Promise<boolean>;
	/** Whether drafting is allowed now; while false the tool is neither described nor run. */
	allowDrafts?(): boolean;
}

export interface LiveTeamsToolDescriptor {
	name: string;
	description: string;
	kind: 'read' | 'edit';
	format: 'teams';
	/** JSON Schema of the parameters, with the required `target` added. */
	inputSchema: Record<string, unknown>;
}

export interface LiveTeamsHost {
	/** Registers a client under `id`; `client` is read on every call, so a restart is followed. */
	register(id: string, client: () => TeamsClient | null | undefined): () => void;
	targets(): { id: string; format: 'teams'; readOnly: boolean }[];
	describe(): LiveTeamsToolDescriptor[];
	call(name: string, call: LiveToolCall): Promise<LiveToolResult>;
}

const channelId = z.string().min(1).max(200).describe('An id from teams_list_channels');
const SCHEMAS = {
	teams_list_channels: z.strictObject({}),
	teams_read_messages: z.strictObject({
		channelId,
		limit: z.number().int().min(1).max(100).default(30),
	}),
	teams_draft_message: z.strictObject({ channelId, text: z.string().trim().min(1).max(20_000) }),
};
type ToolName = keyof typeof SCHEMAS;
const DRAFT: ToolName = 'teams_draft_message';

const DESCRIPTIONS: Record<ToolName, string> = {
	teams_list_channels: `List the channels and chats this person can see (id, name, kind, unread).${UNTRUSTED_NOTE}`,
	teams_read_messages: `Read the latest messages of one channel or chat, oldest first.${UNTRUSTED_NOTE}`,
	teams_draft_message:
		'Draft a message for a channel or chat. The person sees it first and it is posted only if they send it.',
};

function conversations(client: TeamsClient) {
	const { channels, chats } = client.getState();
	return [
		...channels.map(({ id, name, kind, unread }) => ({ id, name, kind: kind as string, unread })),
		...chats.map(({ id, title, unread }) => ({ id, name: title, kind: 'chat', unread })),
	];
}

function parse<N extends ToolName>(name: N, params: unknown): z.infer<(typeof SCHEMAS)[N]> {
	const parsed = SCHEMAS[name].safeParse(params ?? {});
	if (!parsed.success)
		throw new Error(`Invalid ${name} parameters: ${z.prettifyError(parsed.error)}`);
	return parsed.data as z.infer<(typeof SCHEMAS)[N]>;
}

export function createLiveTeamsHost(options: LiveTeamsHostOptions): LiveTeamsHost {
	const clients = new Map<string, () => TeamsClient | null | undefined>();
	const draftsAllowed = () => options.allowDrafts?.() ?? true;

	function clientFor(target: unknown): TeamsClient {
		if (typeof target !== 'string' || target === '')
			throw new Error('Every call needs a target: the id of the workspace to act on.');
		const read = clients.get(target);
		if (!read) throw new Error(`No open workspace is registered as "${target}".`);
		const client = read();
		if (!client) throw new Error(`"${target}" is not connected.`);
		return client;
	}
	function conversation(client: TeamsClient, id: string) {
		const found = conversations(client).find((entry) => entry.id === id);
		if (!found) throw new Error(`There is no channel or chat "${id}" here.`);
		return found;
	}

	async function draft(call: LiveToolCall): Promise<LiveToolResult> {
		const { target, params } = call;
		if (!draftsAllowed()) throw new Error('Drafting messages is turned off for the assistant.');
		const client = clientFor(target);
		const { channelId: id, text } = parse('teams_draft_message', params);
		if (client.getState().schema.state !== 'ok')
			throw new Error(`"${target}" is read-only, so nothing can be posted.`);
		const result = { channelId: id, channelName: conversation(client, id).name, text };
		const sent = await options.review({ target, tool: DRAFT, params, result });
		if (sent !== true)
			return { target, tool: DRAFT, result: { ...result, discarded: true }, changed: false };
		// The person may have signed out, left the chat or lost access while deciding.
		if (clientFor(target) !== client) throw new Error(`"${target}" reconnected; draft it again.`);
		if (!draftsAllowed()) throw new Error('Drafting messages is turned off for the assistant.');
		conversation(client, id);
		const message = client.workspace.chat.post(id, { text });
		if (!message) throw new Error('The message could not be posted.');
		return { target, tool: DRAFT, result: { ...result, messageId: message.id }, changed: true };
	}

	return {
		register(id, client) {
			if (clients.has(id)) throw new Error(`A workspace is already registered as "${id}".`);
			clients.set(id, client);
			return () => {
				if (clients.get(id) === client) clients.delete(id);
			};
		},
		targets: () =>
			[...clients].map(([id, read]) => ({
				id,
				format: 'teams',
				readOnly: read()?.getState().schema.state !== 'ok',
			})),
		describe() {
			if (clients.size === 0) return [];
			return (Object.keys(SCHEMAS) as ToolName[])
				.filter((name) => name !== DRAFT || draftsAllowed())
				.map((name) => ({
					name,
					description: DESCRIPTIONS[name],
					kind: name === DRAFT ? 'edit' : 'read',
					format: 'teams',
					inputSchema: {
						type: 'object',
						additionalProperties: false,
						properties: {
							target: { type: 'string', description: 'The id of the workspace to act on.' },
							params: z.toJSONSchema(SCHEMAS[name], { io: 'input' }) as Record<string, unknown>,
						},
						required: ['target'],
					},
				}));
		},
		async call(name, call) {
			if (!Object.hasOwn(SCHEMAS, name)) throw new Error(`Unknown tool "${name}".`);
			if (name === DRAFT) return draft(call);
			const client = clientFor(call?.target);
			const { target } = call;
			if (name === 'teams_list_channels') {
				parse(name, call.params);
				return { target, tool: name, result: conversations(client), changed: false };
			}
			const { channelId: id, limit } = parse('teams_read_messages', call.params);
			conversation(client, id);
			const result = client.workspace.chat
				.messages(id)
				.filter((message) => !message.deleted)
				.slice(-limit)
				.map(({ id: messageId, authorName, text, ts, replyTo }) => ({
					id: messageId,
					author: authorName,
					text,
					time: new Date(ts).toISOString(),
					...(replyTo && { replyTo }),
				}));
			return { target, tool: name, result, changed: false };
		},
	};
}
