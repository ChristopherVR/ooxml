import type { ProofingProviders } from 'ooxml-core/embedding';
import type { RibbonCommandView, RibbonGroupView } from './ribbon-command-view';

export interface ReviewRibbonState {
	editable: boolean;
	spellCheck: boolean;
	canSpellCheck?: boolean;
	canAccessibility?: boolean;
	accessibilityOpen?: boolean;
	canLanguage?: boolean;
	languageHidden?: boolean;
	canCompare?: boolean;
	canComments?: boolean;
	commentsOpen?: boolean;
	/** The host's proofing services (`customization.proofing`). */
	proofing?: ProofingProviders;
	/** Comments on the current slide (the New Comment badge and Delete Slide Comments). */
	commentCount?: number;
	/** Comments in the whole presentation (Previous / Next / Delete All). */
	totalCommentCount?: number;
	/** The binding wires Previous / Next / Delete to its slides. */
	canNavigateComments?: boolean;
	/** A comment is current (reached with Previous / Next, or picked in the panel). */
	hasActiveComment?: boolean;
}

type Translate = (key: string) => string;

/** Seven canonical groups with host-controlled availability and native intents. */
export function buildReviewRibbon(t: Translate, state: ReviewRibbonState): RibbonGroupView[] {
	const label = (key: string, fallback: string) => {
		const value = t(key);
		return value && value !== key ? value : fallback;
	};
	const command = (
		id: RibbonCommandView['id'],
		key: string,
		fallback: string,
		icon: string,
		options: Partial<RibbonCommandView> = {},
	): RibbonCommandView => ({ id, label: label(key, fallback), icon, ...options });
	const group = (
		id: RibbonGroupView['id'],
		key: string,
		fallback: string,
		commands: RibbonCommandView[],
	): RibbonGroupView => ({ id, label: label(key, fallback), commands });
	const needsService = (service: unknown): Partial<RibbonCommandView> =>
		service
			? {}
			: {
					disabled: true,
					title: label(
						'pptx.review.noProofingService',
						'Your host did not configure this proofing service.',
					),
				};
	return [
		group('review.proofing', 'pptx.review.proofing', 'Proofing', [
			command('review.proofing.spelling', 'pptx.review.spelling', 'Spelling', 'spelling', {
				// With a host's service the command opens its dialog instead of a switch.
				...(state.proofing?.spelling
					? {}
					: {
							active: state.spellCheck,
							pressed: state.spellCheck,
							disabled: state.canSpellCheck === false,
							title: label('pptx.review.toggleSpellCheck', 'Toggle spell check'),
						}),
			}),
			command('review.proofing.thesaurus', 'pptx.review.thesaurus', 'Thesaurus', 'book', {
				...needsService(state.proofing?.thesaurus),
			}),
		]),
		group('review.accessibility', 'pptx.review.accessibility', 'Accessibility', [
			command(
				'review.accessibility.check',
				'pptx.review.accessibilityCheck',
				'Check Accessibility',
				'shield',
				{ disabled: state.canAccessibility === false, active: state.accessibilityOpen },
			),
		]),
		group('review.language', 'pptx.review.language', 'Language', [
			command('review.language.translate', 'pptx.review.translate', 'Translate', 'languages', {
				...needsService(state.proofing?.translation?.languages.length),
			}),
			command('review.language.language', 'pptx.review.language', 'Language', 'globe', {
				disabled: !state.canLanguage,
				hidden: state.languageHidden,
			}),
		]),
		group('review.compare', 'pptx.review.changes', 'Changes', [
			command('review.compare.markAllRead', 'pptx.review.markAllRead', 'Mark All as Read', 'copy', {
				disabled: true,
				title: label(
					'pptx.review.markAllReadHint',
					'Comments in this viewer keep no read state, so there is nothing to mark',
				),
			}),
			command('review.compare.compare', 'pptx.ribbon.compare', 'Compare', 'compare', {
				disabled: !state.editable || !state.canCompare,
				hidden: !state.canCompare,
				title: label('pptx.ribbon.compareTitle', 'Compare presentations'),
			}),
		]),
		group('review.comments', 'pptx.toolbar.comments', 'Comments', [
			command(
				'review.comments.newComment',
				'pptx.review.newComment',
				'New Comment',
				'messagePlus',
				{
					disabled: !state.canComments || !state.editable,
					badge: state.commentCount,
				},
			),
			command('review.comments.delete', 'pptx.common.delete', 'Delete', 'trash', {
				disabled: !state.editable || !state.canNavigateComments || !state.hasActiveComment,
				title: state.hasActiveComment
					? label('pptx.review.deleteCommentTitle', 'Delete the selected comment')
					: label(
							'pptx.review.noSelectedCommentHint',
							'Use Previous or Next to select a comment first',
						),
			}),
			command(
				'review.comments.deleteSlide',
				'pptx.review.deleteSlideComments',
				'Delete Slide Comments',
				'trash',
				{
					disabled: !state.editable || !state.canNavigateComments || !state.commentCount,
				},
			),
			command(
				'review.comments.deleteAll',
				'pptx.review.deleteAllComments',
				'Delete All Comments',
				'trash',
				{
					disabled: !state.editable || !state.canNavigateComments || !state.totalCommentCount,
				},
			),
			command('review.comments.previous', 'pptx.common.previous', 'Previous', 'chevronLeft', {
				disabled: !state.canNavigateComments || !state.totalCommentCount,
				title: state.totalCommentCount
					? label('pptx.review.previousCommentTitle', 'Go to the previous comment')
					: label('pptx.review.noCommentsHint', 'This presentation has no comments'),
			}),
			command('review.comments.next', 'pptx.common.next', 'Next', 'chevronRight', {
				disabled: !state.canNavigateComments || !state.totalCommentCount,
				title: state.totalCommentCount
					? label('pptx.review.nextCommentTitle', 'Go to the next comment')
					: label('pptx.review.noCommentsHint', 'This presentation has no comments'),
			}),
			command(
				'review.comments.showComments',
				'pptx.review.showComments',
				'Show Comments',
				'message',
				{
					disabled: !state.canComments,
					active: state.commentsOpen,
					pressed: state.commentsOpen,
				},
			),
		]),
		group('review.protect', 'pptx.review.protect', 'Protect', [
			command('review.protect.readOnly', 'pptx.review.readOnly', 'Always Open Read-only', 'lock', {
				disabled: true,
			}),
			command(
				'review.protect.restrictPermission',
				'pptx.review.restrictPermission',
				'Restrict Permission',
				'shield',
				{ disabled: true },
			),
		]),
		group('review.ink', 'pptx.review.ink', 'Ink', [
			// The section element runs this one and keeps its pressed state (`ink-visibility.ts`).
			command('review.ink.hideInk', 'pptx.review.hideInk', 'Hide Ink', 'eyeOff'),
		]),
	];
}
