import type { CollaborationState } from 'ooxml-core/collab/light';
import {
	normalizeOfficeLocale,
	SUPPORTED_OFFICE_LOCALES,
	type OfficeLocale,
} from 'ooxml-core/i18n';

/**
 * The shared Share dialog's captions in each display locale the products ship (English, French,
 * German, Spanish, Simplified Chinese, Japanese, Korean), so Word, Excel and Visio need no
 * dictionary entries of their own for it. English is bundled; the others load on first use.
 * `{count}` is replaced by the number of people.
 */
export interface OfficeShareDialogLabels {
	title: string;
	activeTitle: string;
	description: string;
	createTab: string;
	joinTab: string;
	roomName: string;
	yourName: string;
	serverUrl: string;
	serverPlaceholder: string;
	serverHint: string;
	invitation: string;
	invitationPlaceholder: string;
	start: string;
	join: string;
	cancel: string;
	close: string;
	stop: string;
	link: string;
	copy: string;
	copied: string;
	linkHint: string;
	session: string;
	server: string;
	noServer: string;
	people: string;
	you: string;
	peopleCount: string;
	invalidRoom: string;
	/** A peer-to-peer invitation link without its session key, which cannot be joined. */
	missingKey: string;
	statusOff: string;
	statusConnecting: string;
	statusConnected: string;
	statusJoining: string;
	statusDisconnected: string;
	statusError: string;
}

export const SHARE_DIALOG_LOCALES = SUPPORTED_OFFICE_LOCALES;
export type ShareDialogLocale = OfficeLocale;

const en: OfficeShareDialogLabels = {
	title: 'Share',
	activeTitle: 'Sharing',
	description:
		'Edit together with other people. Everyone in the same session sees changes as they are made.',
	createTab: 'Start a session',
	joinTab: 'Join a session',
	roomName: 'Session name',
	yourName: 'Your name',
	serverUrl: 'Server (optional)',
	serverPlaceholder: 'wss://collab.example.com',
	serverHint: 'Without a server, only other windows and tabs of this browser can join.',
	invitation: 'Invitation link or session name',
	invitationPlaceholder: 'Paste a link or type a session name',
	start: 'Start sharing',
	join: 'Join',
	cancel: 'Cancel',
	close: 'Close',
	stop: 'Stop sharing',
	link: 'Invitation link',
	copy: 'Copy',
	copied: 'Copied',
	linkHint: 'Send this link to the people you want to edit with.',
	session: 'Session',
	server: 'Server',
	noServer: 'This browser only',
	people: 'People in this session',
	you: '(you)',
	peopleCount: '{count} in this session',
	invalidRoom: 'Use 1 to 128 letters, digits, hyphens or underscores for the session name.',
	missingKey:
		'This peer-to-peer invitation is missing its session key. Open the full share link you were sent.',
	statusOff: 'Not sharing.',
	statusConnecting: 'Connecting...',
	statusConnected: 'Connected.',
	statusJoining: 'Joining the session...',
	statusDisconnected: 'Disconnected. Changes are kept and sent when the connection returns.',
	statusError: 'The connection failed. Changes are kept and sent when the connection returns.',
};

type Translations = typeof import('./share-dialog-translations').SHARE_DIALOG_TRANSLATIONS;
/** Captions per locale: English, and the others once `loadShareDialogLabels` has loaded them. */
export const SHARE_DIALOG_LABELS: { readonly en: Readonly<OfficeShareDialogLabels> } & Readonly<
	Partial<Translations>
> = { en };

let pending: Promise<void> | undefined;
/** Loads every translation, once. A failed load keeps English and is retried on the next call. */
export const loadShareDialogLabels = (): Promise<void> =>
	(pending ??= import('./share-dialog-translations').then(
		(m) => void Object.assign(SHARE_DIALOG_LABELS, m.SHARE_DIALOG_TRANSLATIONS),
		(error: unknown) => {
			pending = undefined;
			throw error;
		},
	));

/**
 * The captions for a product locale (`fr-CA` uses French), English when it is not shipped or has not
 * loaded yet; `ready` is called when they have.
 */
export function shareDialogLabels(
	locale: string | undefined,
	ready?: () => void,
): OfficeShareDialogLabels {
	const language = normalizeOfficeLocale(locale);
	const labels = SHARE_DIALOG_LABELS[language];
	if (!labels && ready) void loadShareDialogLabels().then(ready, () => undefined);
	return labels ?? en;
}

/** What a session is doing, as the Share dialog and File > Share say it. */
export function shareStatusText(
	state: Pick<CollaborationState, 'status' | 'synced'>,
	labels: OfficeShareDialogLabels,
): string {
	switch (state.status) {
		case 'connected':
			return state.synced ? labels.statusConnected : labels.statusJoining;
		case 'connecting':
			return labels.statusConnecting;
		case 'disconnected':
			return labels.statusDisconnected;
		case 'error':
			return labels.statusError;
		default:
			return labels.statusOff;
	}
}
