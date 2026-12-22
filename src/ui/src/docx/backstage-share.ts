import { shareDialogLabels, shareStatusText } from '../dialog/share-dialog-locales';
import { definePresence, type PresenceParticipant } from '../presence';
import { heading, paragraph, primary, type PageContext } from './backstage-pages';

type PresenceElement = HTMLElement & { participants: PresenceParticipant[] };

/**
 * File > Share: what the collaboration session is doing, who is in it, and the button that opens
 * the Share dialog. The captions are the dialog's own, so the two always say the same.
 */
export function renderShare({ handlers, content }: PageContext): void {
	const labels = shareDialogLabels(handlers.locale());
	const session = handlers.sharing();
	const state = session.state();
	const status = paragraph(shareStatusText(state, labels));
	status.setAttribute('role', 'status');
	const open = primary(state.active ? labels.link : labels.start, () => {
		handlers.close();
		handlers.fileCommand('share');
	});
	open.dataset.share = 'open';
	const children: HTMLElement[] = [
		heading(labels.title),
		paragraph(labels.description),
		...(state.active ? [paragraph(`${labels.session}: ${state.roomId ?? ''}`)] : []),
		status,
	];
	if (state.active) {
		definePresence();
		const people = document.createElement('office-ui-presence') as PresenceElement;
		people.setAttribute('label', labels.people);
		people.participants = state.people.map((person) => ({
			id: String(person.clientId),
			name: person.name,
			color: person.color,
			...(person.self ? { self: true } : {}),
		}));
		const stop = primary(labels.stop, () => session.stop());
		stop.dataset.share = 'stop';
		children.push(people, open, stop);
	} else children.push(open, paragraph(labels.serverHint, 'dve-backstage-muted'));
	content.replaceChildren(...children);
}
