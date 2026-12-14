import { html, nothing } from 'lit';
import type { Attachment, ChatDraft, TeamsClient, TeamsState } from 'ooxml-core/teams';
import type { ChatSendDetail } from '../chat-composer';
import { confirmTeams } from './dialogs';
import { teamsI18n, type TeamsI18n } from '../i18n/translator';

/** A thread shares the existing message controls and core actions. No document mapping lives here. */
export function threadPane(
	state: TeamsState,
	client: TeamsClient,
	openFile: (attachment: Attachment) => void,
	close: () => void,
	highlightId = '',
	i18n: TeamsI18n = teamsI18n(),
) {
	const thread = state.thread;
	if (!thread) return nothing;
	const { t } = i18n;
	return html`<aside
		class="thread-pane"
		aria-label=${t('thread.title')}
		@keydown=${(event: KeyboardEvent) => {
			if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing) return;
			// Leave nested menus and dialogs in control of their own keyboard shortcuts.
			const path = event.composedPath();
			const inHeader = path.some(
				(node) => node instanceof HTMLElement && node.matches('.thread-head'),
			);
			const origin = path[0];
			const inDraft = origin instanceof HTMLTextAreaElement;
			const onMessage =
				origin instanceof HTMLElement &&
				origin.hasAttribute('data-message-id') &&
				!event.altKey &&
				!event.ctrlKey &&
				!event.metaKey &&
				!event.shiftKey;
			if (!inHeader && !inDraft && !onMessage) return;
			event.preventDefault();
			close();
		}}
	>
		<header class="thread-head">
			<h2 tabindex="-1" data-thread-heading>${t('thread.title')}</h2>
			<button
				type="button"
				@click=${() => client.followThread(state.selectedChannelId, thread.root.id, !state.threadFollowed)}
			>
				${t(state.threadFollowed ? 'thread.unfollow' : 'thread.follow')}
			</button>
			<button type="button" @click=${close}>${t('thread.close')}</button>
		</header>
		<office-ui-chat-list
			.messages=${[thread.root, ...thread.replies]}
			.pinnedIds=${state.pinned.map((p) => p.message.id)}
			self-id=${state.user.id}
			?moderator=${state.moderator}
			.highlightId=${highlightId}
			@office-chat-pin=${(e: CustomEvent<{ messageId: string }>) => client.pinMessage(e.detail.messageId)}
			@office-chat-unpin=${(e: CustomEvent<{ messageId: string }>) => client.unpinMessage(e.detail.messageId)}
			@office-chat-react=${(e: CustomEvent<{ messageId: string; emoji: string }>) => client.toggleReaction(e.detail.messageId, e.detail.emoji)}
			@office-chat-reply=${(e: CustomEvent<{ messageId: string }>) => client.startReply(e.detail.messageId)}
			@office-chat-edit=${(e: CustomEvent<{ messageId: string }>) => client.startEdit(e.detail.messageId)}
			@office-chat-delete=${(e: CustomEvent<{ messageId: string; moderation?: boolean }>) => void confirmTeams({ t, host: e.target as Element }, t(e.detail.moderation ? 'chat.confirmHide' : 'chat.confirmDelete'), { confirmKey: 'chat.delete', danger: true }).then((ok) => ok && client.deleteMessage(e.detail.messageId))}
			@office-chat-open-file=${(e: CustomEvent<{ attachment: Attachment }>) => openFile(e.detail.attachment)}
		></office-ui-chat-list>
		<office-ui-chat-composer
			.focusShortcut=${true}
			.typing=${state.typing}
			.replyingTo=${state.replyingTo?.authorName ?? null}
			.editing=${state.editing !== null}
			.value=${state.draft.text}
			.files=${state.draft.files}
			.missingFiles=${state.draft.missingFiles}
			.mentionTargets=${state.mentionTargets}
			@office-chat-draft=${(e: CustomEvent<ChatDraft>) => client.setDraft(e.detail)}
			placeholder=${t('thread.replyPlaceholder')}
			@office-chat-typing=${() => client.notifyTyping()}
			@office-chat-cancel=${() => client.cancelCompose()}
			@office-chat-send=${(e: CustomEvent<ChatSendDetail>) => {
				const current = client.getState();
				if (!current.editing && !current.replyingTo) client.startReply(thread.root.id);
				void client.send(e.detail);
			}}
		></office-ui-chat-composer>
	</aside>`;
}
