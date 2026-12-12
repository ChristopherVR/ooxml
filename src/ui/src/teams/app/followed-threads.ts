import { html } from 'lit';
import type { FollowedThread, TeamsClient, TeamsState } from 'ooxml-core/teams';
import { teamsI18n, type TeamsI18n } from '../i18n/translator';
import { restoreListFocus } from './list-focus';

export function followedThreads(
	state: TeamsState,
	client: TeamsClient,
	open: (thread: FollowedThread) => void,
	unreadOnly: boolean,
	filter: (unreadOnly: boolean) => void,
	i18n: TeamsI18n = teamsI18n(),
) {
	const { t, tn } = i18n;
	const preview = ({ root }: FollowedThread) =>
		root.text || root.attachments[0]?.name || t('followed.sharedFile');
	const threads = state.followedThreads.filter((thread) => !unreadOnly || thread.unread > 0);
	return html`<section class="followed-threads" aria-label=${t('followed.title')}>
		<h1 tabindex="-1">${t('followed.title')}</h1>
		<p>${t('followed.intro')}</p>
		<fieldset>
			<legend>${t('followed.autoFollow')}</legend>
			<label
				><input
					type="checkbox"
					.checked=${state.threadFollowSettings.started}
					@change=${(event: Event) => client.setThreadFollowSettings({ started: (event.target as HTMLInputElement).checked })}
				/>
				${t('followed.started')}</label
			>
			<label
				><input
					type="checkbox"
					.checked=${state.threadFollowSettings.replied}
					@change=${(event: Event) => client.setThreadFollowSettings({ replied: (event.target as HTMLInputElement).checked })}
				/>
				${t('followed.replied')}</label
			>
		</fieldset>
		<label
			><input
				type="checkbox"
				.checked=${unreadOnly}
				@change=${(event: Event) => filter((event.target as HTMLInputElement).checked)}
			/>
			${t('followed.unreadOnly')}</label
		>
		<ul>
			${
				threads.length
					? threads.map((thread, index) => {
							const channelLabel = `followed-channel-${index}`;
							const threadLabel = `followed-preview-${index}`;
							const description = `${channelLabel} ${threadLabel}`;
							return html`<li data-unread=${String(thread.unread > 0)}>
								<button
									type="button"
									@click=${() => open(thread)}
									aria-label=${t('followed.open', {
										channel: thread.channelName,
										text: thread.root.deleted ? t('followed.deletedMessage') : preview(thread),
									})}
								>
									<strong id=${channelLabel}># ${thread.channelName}</strong
									><span id=${threadLabel}
										>${thread.root.deleted ? t('chat.deleted') : preview(thread)}</span
									>
									<small
										>${tn('chat.replies', thread.replyCount)} ·
										${new Date(thread.updatedAt).toLocaleString(i18n.intl)}</small
									></button
								><span
									>${thread.unread > 0 ? t('followed.unreadCount', { count: thread.unread }) : t('followed.read')}</span
								><button
									type="button"
									aria-describedby=${description}
									@click=${(event: Event) => {
										if (unreadOnly) restoreListFocus(event.currentTarget);
										client.markThreadRead(thread.channelId, thread.root.id, thread.unread > 0);
									}}
								>
									${t(thread.unread > 0 ? 'activity.markRead' : 'activity.markUnread')}</button
								><button
									type="button"
									aria-describedby=${description}
									@click=${(event: Event) => {
										restoreListFocus(event.currentTarget);
										client.followThread(thread.channelId, thread.root.id, false);
									}}
								>
									${t('thread.unfollow')}
								</button>
							</li>`;
						})
					: html`<li>${t(unreadOnly ? 'followed.noneUnread' : 'followed.none')}</li>`
			}
		</ul>
	</section>`;
}
