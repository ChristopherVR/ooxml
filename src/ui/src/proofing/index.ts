/**
 * The proofing dialogs every product shows with the services of its host (`customization.proofing`).
 * Loaded when a command first runs. Nothing is sent anywhere but to those services.
 */
import type { ProofingProviders } from 'ooxml-core/embedding';
import { mountPoint, type MessageDialogHost } from '../dialog/message-dialogs';
import { ThesaurusPage, TranslatePage, type ProofingSource } from './lookup-pages';
import {
	defineProofingDialog,
	type OfficeUiProofingDialog,
	type ProofingPage,
} from './proofing-dialog';
import { DictionaryPage, SpellingPage, type SpellingDocument } from './spelling-pages';

export { defineProofingDialog } from './proofing-dialog';
export type { ProofingSource } from './lookup-pages';
export type { SpellingDocument, SpellingSpot } from './spelling-pages';

export interface ProofingDialogContext {
	readonly providers: ProofingProviders;
	/** The display language; also the proofing language when the host names none. */
	readonly locale: string;
	readonly host: MessageDialogHost;
	/** Runs once the dialog is gone. */
	readonly closed?: (() => void) | undefined;
	/** The words Ignore All passes over, where the text is also marked while it is typed. */
	readonly ignoredWords?: Set<string> | undefined;
	/** Runs once Custom Dictionary, which may have changed the dictionary, is gone. */
	readonly dictionaryClosed?: (() => void) | undefined;
}

function show(context: ProofingDialogContext, page: ProofingPage): void {
	const parent = mountPoint(context.host);
	const doc = parent?.ownerDocument;
	if (!parent || !doc) return;
	defineProofingDialog(doc.defaultView?.customElements);
	const dialog = doc.createElement('office-ui-proofing-dialog') as OfficeUiProofingDialog;
	dialog.locale = context.locale;
	dialog.page = page;
	parent.appendChild(dialog);
	if (context.closed) dialog.signal.addEventListener('abort', context.closed, { once: true });
}

const languageOf = ({ providers, locale }: ProofingDialogContext) => providers.language ?? locale;

export function openThesaurus(context: ProofingDialogContext, source: ProofingSource): void {
	const provider = context.providers.thesaurus;
	if (provider) show(context, new ThesaurusPage(provider, languageOf(context), source));
}

export function openTranslate(context: ProofingDialogContext, source: ProofingSource): void {
	const provider = context.providers.translation;
	if (provider) show(context, new TranslatePage(provider, languageOf(context), source));
}

export function openSpelling(context: ProofingDialogContext, document: SpellingDocument): void {
	const provider = context.providers.spelling;
	if (!provider) return;
	const dictionary = provider.userWords
		? () => openCustomDictionary({ ...context, closed: undefined })
		: undefined;
	show(
		context,
		new SpellingPage(provider, languageOf(context), document, dictionary, context.ignoredWords),
	);
}

export function openCustomDictionary(context: ProofingDialogContext): void {
	const provider = context.providers.spelling;
	if (!provider?.userWords) return;
	const closed = () => {
		context.closed?.();
		context.dictionaryClosed?.();
	};
	show({ ...context, closed }, new DictionaryPage(provider, languageOf(context)));
}
