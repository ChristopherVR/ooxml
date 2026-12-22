/**
 * Review > Spelling, Thesaurus and Translate through the services the host supplied
 * (`customization.proofing`). The dialogs load when a command runs; without a service Spelling
 * stays the browser checker's switch and the other two stay disabled.
 *
 * @module render/review-proofing
 */
import type { ProofingProviders } from 'ooxml-core/embedding';
import { captureInlineSelection } from './inline-symbol';
import type { ReviewCommentsHost } from './review-comment-commands';

export interface ReviewProofingInput {
	readonly providers: ProofingProviders;
	/** The binding's review host as it is now: its slides change while the dialog is open. */
	readonly host: () => ReviewCommentsHost | null | undefined;
	readonly editable: boolean;
	/** The binding's translator; it also says which language the dialogs show. */
	readonly translate: (key: string) => string;
	/** Where the command was used: its document and theme host the dialog. */
	readonly origin: Element;
}

type ProofingCommand = 'spelling' | 'thesaurus' | 'translate';

function proofingCommand(id: string, providers: ProofingProviders): ProofingCommand | undefined {
	if (id === 'review.proofing.spelling' && providers.spelling) return 'spelling';
	if (id === 'review.proofing.thesaurus' && providers.thesaurus) return 'thesaurus';
	if (id === 'review.language.translate' && providers.translation) return 'translate';
	return undefined;
}

/** Runs a command a host's service answers; false leaves it to the binding. */
export function runReviewProofing(id: string, input: ReviewProofingInput): boolean {
	const command = proofingCommand(id, input.providers);
	if (!command) return false;
	const { host, editable, providers, origin } = input;
	// The caret is read now: the dialog takes the focus, and the module below is still loading.
	const selection =
		command === 'spelling'
			? undefined
			: captureInlineSelection(origin.ownerDocument, command === 'thesaurus');
	void import('./review-proofing-dialogs')
		.then(({ openReviewProofing }) =>
			openReviewProofing(command, {
				providers,
				host,
				editable,
				selection,
				locale: input.translate('pptx.addIns.manifestLocale'),
				origin,
			}),
		)
		.catch((error: unknown) => {
			selection?.release();
			console.error('The proofing dialogs could not be loaded.', error);
		});
	return true;
}
