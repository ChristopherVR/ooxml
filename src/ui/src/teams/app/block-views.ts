// What each building block shows: the `office-ui-*` element of one block over the state of a
// client or a mounted <teams-app>, wired exactly as the app wires it. `blocks.ts` keeps the hosts
// and the subscription; this module only renders.
import { html, nothing, render, type TemplateResult } from 'lit';
import type { TeamsClient, TeamsState } from 'ooxml-core/teams';
import type { ChatSendDetail } from '../chat-composer';
import { teamsI18n, type TeamsI18n } from '../i18n/translator';
import type { TeamsHandle } from './handle';
import { meetingCards } from './chat-app';
import { confirmTeams, promptTeamsName } from './dialogs';
import type { OpenFileDetail } from './teams-app';

/** The blocks, in the order the app lays them out. */
export const TEAMS_BLOCKS = [
	'channels',
	'messages',
	'composer',
	'prejoin',
	'call-controls',
	'call',
] as const;
export type TeamsBlockKind = (typeof TEAMS_BLOCKS)[number];

/**
 * What the blocks read and act on: a core client (from `createTeams`, your own UI only) or the
 * handle of a mounted Teams binding (the blocks then follow the app on screen and its restarts).
 */
export type TeamsBlockSource = TeamsClient | TeamsHandle;

export interface TeamsBlockOptions {
	/** Display language of the blocks; default English. */
	locale?: string | undefined;
	/** Open an attachment. Default: open its link in a new tab. */
	onOpenFile?: ((detail: OpenFileDetail) => void) | undefined;
	/** New channel was pressed. Default: ask for a name and create it. */
	onCreateChannel?: (() => void) | undefined;
	/** The call's Chat or People button was pressed (the panels are the host's). */
	onCallPanel?: ((panel: 'chat' | 'people') => void) | undefined;
	/** A message's Delete was pressed. Default: confirm in a dialog, then delete. */
	onDeleteMessage?: ((messageId: string) => void) | undefined;
}

const isHandle = (source: TeamsBlockSource): source is TeamsHandle => 'element' in source;
const clientOf = (source: TeamsBlockSource | null): TeamsClient | null =>
	!source ? null : isHandle(source) ? source.client : source;

interface Context {
	state: TeamsState;
	client: TeamsClient;
	source: TeamsBlockSource;
	options: TeamsBlockOptions;
	i18n: TeamsI18n;
	host: HTMLElement;
}

const callHeading = (call: NonNullable<TeamsState['call']>): string =>
	call.kind === 'channel' ? `# ${call.channelName}` : call.channelName;

async function openAttachment(
	{ client, options, state }: Context,
	attachment: OpenFileDetail['attachment'],
): Promise<void> {
	const url = await client.fileUrl(attachment);
	const channelId = (attachment as { channelId?: string }).channelId ?? state.selectedChannelId;
	const detail: OpenFileDetail = { attachment, url, ...(channelId ? { channelId } : {}) };
	if (options.onOpenFile) return options.onOpenFile(detail);
	if (url) globalThis.open?.(url, '_blank', 'noopener');
}

function channels({ state, client, source, options, i18n, host }: Context): TemplateResult {
	const select = (id: string): void => {
		if (isHandle(source)) source.selectChannel(id);
		else client.select(id);
	};
	const create = (): void => {
		if (options.onCreateChannel) return options.onCreateChannel();
		void promptTeamsName({ t: i18n.t, host }, i18n.t('channel.name'), '').then((name) => {
			if (name) client.createChannel(name);
		});
	};
	return html`<office-ui-channel-list
		locale=${options.locale ?? ''}
		selected-id=${state.selectedChannelId}
		.channels=${state.channels}
		@office-channel-select=${(e: CustomEvent<{ id: string }>) => select(e.detail.id)}
		@office-channel-create=${create}
	></office-ui-channel-list>`;
}

function messages(context: Context): TemplateResult {
	const { state, client, options, i18n, host } = context;
	const remove = (messageId: string, moderation?: boolean): void => {
		if (options.onDeleteMessage) return options.onDeleteMessage(messageId);
		const question = i18n.t(moderation ? 'chat.confirmHide' : 'chat.confirmDelete');
		void confirmTeams({ t: i18n.t, host }, question, {
			confirmKey: 'chat.delete',
			danger: true,
		}).then((ok) => ok && client.deleteMessage(messageId));
	};
	return html`<office-ui-chat-list
		locale=${options.locale ?? ''}
		.messages=${state.posts}
		.replyCounts=${state.replyCounts}
		.pinnedIds=${state.pinned.map((p) => p.message.id)}
		self-id=${state.user.id}
		?moderator=${state.moderator}
		.meetings=${meetingCards(state.meetings, Date.now())}
		@office-chat-meeting=${(e: CustomEvent<{ meetingId: string; action: 'join' | 'open' }>) =>
			e.detail.action === 'join' ? void client.joinMeeting(e.detail.meetingId) : undefined}
		@office-chat-pin=${(e: CustomEvent<{ messageId: string }>) =>
			client.pinMessage(e.detail.messageId)}
		@office-chat-unpin=${(e: CustomEvent<{ messageId: string }>) =>
			client.unpinMessage(e.detail.messageId)}
		@office-chat-react=${(e: CustomEvent<{ messageId: string; emoji: string }>) =>
			client.toggleReaction(e.detail.messageId, e.detail.emoji)}
		@office-chat-thread=${(e: CustomEvent<{ messageId: string }>) =>
			client.openThread(e.detail.messageId)}
		@office-chat-reply=${(e: CustomEvent<{ messageId: string }>) =>
			client.startReply(e.detail.messageId)}
		@office-chat-edit=${(e: CustomEvent<{ messageId: string }>) =>
			client.startEdit(e.detail.messageId)}
		@office-chat-delete=${(e: CustomEvent<{ messageId: string; moderation?: boolean }>) =>
			remove(e.detail.messageId, e.detail.moderation)}
		@office-chat-open-file=${(e: CustomEvent<{ attachment: OpenFileDetail['attachment'] }>) =>
			void openAttachment(context, e.detail.attachment)}
	></office-ui-chat-list>`;
}

function composer({ state, client, options, i18n }: Context): TemplateResult {
	const chat = state.chats.find((c) => c.id === state.selectedChannelId);
	const channel = state.channel;
	const placeholder = chat
		? i18n.t('app.messageTo', { name: chat.title })
		: channel
			? i18n.t('app.messageTo', { name: `# ${channel.name}` })
			: i18n.t('app.createChannelFirst');
	return html`<office-ui-chat-composer
		locale=${options.locale ?? ''}
		.typing=${state.typing}
		.replyingTo=${state.replyingTo?.authorName ?? null}
		.editing=${state.editing !== null}
		.value=${state.draft.text}
		.files=${state.draft.files}
		.missingFiles=${state.draft.missingFiles}
		.mentionTargets=${state.mentionTargets}
		?disabled=${!channel}
		placeholder=${placeholder}
		@office-chat-draft=${(e: CustomEvent<TeamsState['draft']>) => client.setDraft(e.detail)}
		@office-chat-typing=${() => client.notifyTyping()}
		@office-chat-cancel=${() => client.cancelCompose()}
		@office-chat-send=${(e: CustomEvent<ChatSendDetail>) => void client.send(e.detail)}
	></office-ui-chat-composer>`;
}

function prejoin({ state, client, options }: Context): TemplateResult | typeof nothing {
	const call = state.call;
	if (call?.phase !== 'prejoin') return nothing;
	return html`<office-ui-prejoin
		locale=${options.locale ?? ''}
		heading=${callHeading(call)}
		name=${state.user.name}
		.preview=${call.preview as unknown as MediaStream | null}
		?audio=${call.prejoin.audio}
		?video=${call.prejoin.video}
		@office-prejoin-change=${(e: CustomEvent<{ audio?: boolean; video?: boolean }>) =>
			void client.setPrejoin(e.detail)}
		@office-prejoin-join=${() => void client.joinCall()}
		@office-prejoin-cancel=${() => client.leaveCall()}
	></office-ui-prejoin>`;
}

function callControls({ state, client, options }: Context): TemplateResult | typeof nothing {
	const call = state.call;
	if (!call || call.phase === 'prejoin') return nothing;
	const self = call.self;
	const act = (action: string): void => {
		if (action === 'chat' || action === 'people') options.onCallPanel?.(action);
		else if (action === 'leave') client.leaveCall();
		else if (action === 'mic') client.toggleMic();
		else if (action === 'camera') void client.toggleCamera();
		else if (action === 'screen') void client.toggleScreenShare();
		else if (action === 'hand') client.toggleHand();
	};
	return html`<office-ui-call-controls
		locale=${options.locale ?? ''}
		heading=${callHeading(call)}
		started-at=${call.startedAt ?? 0}
		?mic=${self?.state.audio}
		?camera=${self?.state.video}
		?screen=${self?.state.screen}
		?hand=${self?.state.hand}
		?share-unavailable=${typeof navigator.mediaDevices?.getDisplayMedia !== 'function'}
		@office-call-action=${(e: CustomEvent<{ action: string }>) => act(e.detail.action)}
	></office-ui-call-controls>`;
}

function callStage({ state, options }: Context): TemplateResult | typeof nothing {
	const call = state.call;
	if (!call || call.phase === 'prejoin') return nothing;
	return html`<office-ui-call-grid
		locale=${options.locale ?? ''}
		.participants=${call.participants.map((p) => ({
			id: p.id,
			name: p.name,
			self: p.self,
			stream: p.stream as unknown as MediaStream | null,
			audio: p.state.audio,
			video: p.state.video,
			screen: p.state.screen,
			hand: p.state.hand,
			connection: p.connection,
		}))}
	></office-ui-call-grid>`;
}

const RENDERERS: Record<TeamsBlockKind, (context: Context) => TemplateResult | typeof nothing> = {
	channels,
	messages,
	composer,
	prejoin,
	'call-controls': callControls,
	call: callStage,
};

/** Renders one block into `host` for the given state; `nothing` without a client. */
export function renderTeamsBlock(
	host: HTMLElement,
	kind: TeamsBlockKind,
	source: TeamsBlockSource | null,
	options: TeamsBlockOptions = {},
): void {
	const client = clientOf(source);
	const state = source?.getState() ?? null;
	const i18n = teamsI18n(options.locale);
	render(
		source && client && state
			? RENDERERS[kind]({ state, client, source, options, i18n, host })
			: nothing,
		host,
	);
}
