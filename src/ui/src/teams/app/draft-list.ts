import { html, nothing } from 'lit';
import type { DraftContext, TeamsClient, TeamsState } from 'ooxml-core/teams';
import { teamsI18n, type TeamsI18n } from '../i18n/translator';
import { confirmTeams } from './dialogs';

export function draftList(
	state: TeamsState,
	client: TeamsClient,
	open: (context: DraftContext) => void,
	i18n: TeamsI18n = teamsI18n(),
) {
	const { t, tn } = i18n;
	return html`<section class="followed-threads" aria-label=${t('drafts.title')}>
		<h1 tabindex="-1">${t('drafts.title')}</h1>
		<p>${t('drafts.intro')}</p>
		<ul>
			${
				state.drafts.length
					? state.drafts.map((draft, index) => {
							const channel = state.channels.find((item) => item.id === draft.context.channelId);
							const chat = state.chats.find((item) => item.id === draft.context.channelId);
							const name = chat?.title ?? channel?.name;
							if (name === undefined) return nothing;
							const text = draft.text.trim();
							const body =
								text || (draft.files[0]?.name ?? draft.missingFiles[0] ?? t('drafts.attachments'));
							const locationId = `draft-location-${index}`;
							const previewId = `draft-preview-${index}`;
							return html`<li>
								<button
									type="button"
									aria-label=${t('drafts.resume', {
										channel: name,
										text: text.slice(0, 80) || body,
									})}
									@click=${() => open(draft.context)}
								>
									<strong id=${locationId}>${chat ? name : `# ${name}`}</strong
									><span id=${previewId}>${body}</span
									><small
										>${draft.context.editId ? t('drafts.edit') : draft.context.threadId ? t('drafts.threadReply') : t(chat ? 'rail.chat' : 'drafts.newPost')}
										·
										${tn('drafts.attachmentCount', draft.files.length + draft.missingFiles.length)}</small
									></button
								><button
									type="button"
									aria-describedby=${`${locationId} ${previewId}`}
									@click=${async (event: Event) => {
										const trigger = event.currentTarget;
										if (!(trigger instanceof HTMLButtonElement)) return;
										const discard = await confirmTeams(
											{ t, host: trigger },
											t('drafts.confirmDiscard'),
											{
												confirmKey: 'common.discard',
												danger: true,
											},
										);
										if (!discard) return;
										const row = trigger.closest('li');
										const previous = row?.previousElementSibling;
										const list = trigger.closest('section');
										client.discardDraft(draft.context);
										requestAnimationFrame(() => {
											const remaining = row?.isConnected ? row : previous;
											(remaining?.querySelector('button') ?? list?.querySelector('h1'))?.focus();
										});
									}}
								>
									${t('drafts.discard')}
								</button>
							</li>`;
						})
					: html`<li>${t('drafts.none')}</li>`
			}
		</ul>
	</section>`;
}
