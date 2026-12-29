import type { ProofingProviders } from 'ooxml-core/embedding';
import type { RibbonCommandView, RibbonGroupView } from './ribbon-command-view';

/** The commands of Hide Ink's menu, sent as `command-request` ids. */
export type InkDeleteCommandId = 'review.ink.deleteSlide' | 'review.ink.deleteAll';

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
	/**
	 * Unread comments in the whole presentation (`CommentReadState.ribbon`). Undefined while the
	 * host has read state off, which leaves Mark All as Read disabled with that reason.
	 */
	commentReadState?: { unread: number; showBadge: boolean };
	/** The slides others changed, in a shared session; undefined outside one. */
	slideChanges?: { count: number };
	/**
	 * Whether there is ink that can be deleted, and the rows the host hid (`inkToDelete`). Omitted
	 * by a binding that does not run the delete commands, which leaves Hide Ink without its menu.
	 */
	ink?: { onSlide: boolean; inDeck: boolean; hidden?: ReadonlySet<string> };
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
	const readState = state.commentReadState;
	// In a shared session the command also covers the slides others changed, and says so.
	const changed = state.slideChanges?.count ?? 0;
	const unread = (readState?.unread ?? 0) + changed;
	const markAllRead: Partial<RibbonCommandView> =
		!readState && !state.slideChanges
			? {
					disabled: true,
					title: label('pptx.review.readStateOffHint', 'Unread comments are not marked here'),
				}
			: unread === 0
				? {
						disabled: true,
						title: state.slideChanges
							? label('pptx.slideChanges.nothingUnread', 'There is nothing unread')
							: label('pptx.review.allCommentsReadHint', 'There are no unread comments'),
					}
				: {
						title: `${
							state.slideChanges
								? label(
										'pptx.slideChanges.markAllReadTitle',
										'Mark every comment and slide change as read',
									)
								: label(
										'pptx.review.markAllReadTitle',
										'Mark every comment in this presentation as read',
									)
						} (${unread})`,
						...(changed > 0 || readState?.showBadge ? { badge: unread } : {}),
					};
	const showChanges: Partial<RibbonCommandView> = state.slideChanges
		? { title: label('pptx.review.showChangesTitle', 'List the slides that others changed') }
		: {
				// Shown only in a shared session: another wide button collapses the tab's groups.
				hidden: true,
				disabled: true,
				title: label(
					'pptx.review.showChangesOffHint',
					'Changes by others are listed while you share the presentation',
				),
			};
	const inkRow = (id: InkDeleteCommandId, key: string, fallback: string, present: boolean) => ({
		id,
		label: label(key, fallback),
		...(state.editable && present
			? {}
			: {
					disabled: true,
					...(present
						? {}
						: { title: label('pptx.review.noInkHint', 'There is no ink to delete') }),
				}),
	});
	const { ink } = state;
	const inkRows = ink
		? [
				inkRow(
					'review.ink.deleteSlide',
					'pptx.review.deleteInkSlide',
					'Delete All Ink on This Slide',
					ink.onSlide,
				),
				inkRow(
					'review.ink.deleteAll',
					'pptx.review.deleteInkAll',
					'Delete All Ink in This Presentation',
					ink.inDeck,
				),
			].filter(({ id }) => !ink.hidden?.has(id))
		: [];
	const inkMenu: Partial<RibbonCommandView> = inkRows.length
		? { menu: { label: label('pptx.review.deleteInkMenu', 'Delete ink'), items: inkRows } }
		: {};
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
			command(
				'review.compare.markAllRead',
				'pptx.review.markAllRead',
				'Mark All as Read',
				'copy',
				markAllRead,
			),
			command(
				'review.compare.showChanges',
				'pptx.review.showChanges',
				'Show Changes',
				'list',
				showChanges,
			),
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
			command('review.ink.hideInk', 'pptx.review.hideInk', 'Hide Ink', 'eyeOff', inkMenu),
		]),
	];
}
