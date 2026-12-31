<script lang="ts">
	import {
		buildReviewRibbon,
		commentCounts,
		findCommentLocation,
		isReviewCommentCommand,
		reviewClearState,
		runReviewClearCommand,
		runReviewCommentCommand,
		runReviewProofing,
		trackActiveComment,
	} from 'ooxml-ui/pptx';
	import type { ReviewCommentsHost, RibbonCommandRequestEvent } from 'ooxml-ui/pptx';
	/**
	 * ReviewTab: the ribbon's Review tab, at React's `ReviewSection` control set
	 * (Proofing / Accessibility / Language / Changes / Comments / Protect).
	 *
	 * The tab is thin presentation: the audit itself lives in
	 * `ReviewAccessibilityPanel.svelte` (which calls the shared
	 * `collectAccessibilityIssues`), and comment threading lives in
	 * `ReviewCommentsPanel.svelte`. Both open in the same docked popover, so
	 * only one panel is on screen at a time.
	 *
	 * Thesaurus and Translate need a proofing service of the host. Read Only and Restrict
	 * Permission are disabled placeholders in every binding including React; the section runs Hide Ink.
	 * Previous / Next / Delete walk the deck's comments (shared runner). They are rendered rather than dropped so a user
	 * on Svelte sees the same tab a user on React does; see `RecordTab.svelte`
	 * for why the placeholder labels resolve through `keyToLabel`.
	 */
	import type { PptxSlide } from 'pptx-viewer-core';
	import { onMount } from 'svelte';

	import { useTranslator } from '../../../../i18n/context';
	import type { EditorState } from '../../../editor/editor-state.svelte';
	import type { ChromeUiState } from '../../../state/chrome-ui.svelte';
	import {
		useCommentRead,
		useCommentReadController,
	} from '../../../state/comment-read-state.svelte';
	import { useViewerCustomization } from '../../../state/viewer-customization.svelte';
	import AccessibilityPane from './AccessibilityPane.svelte';

	const {
		chromeUi,
		slides,
		onnavigate,
		editor,
		oncompare,
		onlanguage,
		spellCheck = false,
		onspellcheckchange,
	}: {
		chromeUi?: ChromeUiState;
		slides: readonly PptxSlide[];
		onnavigate: (slideIndex: number, elementId?: string) => void;
		editor?: EditorState;
		oncompare?: () => void;
		onlanguage?: () => void;
		spellCheck?: boolean;
		onspellcheckchange?: (enabled: boolean) => void;
	} = $props();
	const t = useTranslator();
	const customization = useViewerCustomization();
	const readController = useCommentReadController();
	const read = useCommentRead();

	// The viewer shows the pane; without one around it (the phone menu) this tab does.
	let localPane = $state(false);
	const paneOpen = $derived(chromeUi ? chromeUi.accessibilityOpen : localPane);
	function togglePane(): void {
		if (chromeUi) {
			chromeUi.accessibilityOpen = !chromeUi.accessibilityOpen;
		} else {
			localPane = !localPane;
		}
	}
	// Previous / Next / Delete walk the whole deck; the cursor follows the user's own picks too.
	let activeCommentId = $state<string | null>(null);
	onMount(() =>
		trackActiveComment(document, (id) => {
			activeCommentId = id;
		}),
	);
	const commentsHost: ReviewCommentsHost | null = $derived.by(() => {
		if (!editor) {
			return null;
		}
		return {
			slides: () => editor.slides,
			currentSlide: () => editor.currentSlideIndex,
			goToSlide: (index) => onnavigate(index),
			ensureCommentsOpen: () => chromeUi?.toggleComments(true),
			applyComments: (changes) => {
				const next = editor.slides.map((slide, index) => {
					const change = changes.find((candidate) => candidate.slideIndex === index);
					return change ? { ...slide, comments: change.comments } : slide;
				});
				editor.commitSlides(next);
			},
			deck: {
				slides: () => editor.slides,
				commit: (next) => editor.commitSlides([...next]),
			},
		};
	});
	const commentTotals = $derived(
		commentCounts(editor?.slides ?? [], editor?.currentSlideIndex ?? 0),
	);
	const groups = $derived(
		buildReviewRibbon(t, {
			editable: editor?.editable ?? false,
			spellCheck,
			proofing: customization.resolved.proofing,
			canSpellCheck: Boolean(onspellcheckchange),
			canAccessibility: true,
			accessibilityOpen: paneOpen,
			canLanguage: Boolean(onlanguage),
			canCompare: Boolean(oncompare),
			canComments: Boolean(editor && chromeUi),
			commentsOpen: chromeUi?.commentsOpen,
			commentCount: commentTotals.slide,
			totalCommentCount: commentTotals.total,
			canNavigateComments: commentsHost !== null,
			hasActiveComment: findCommentLocation(editor?.slides ?? [], activeCommentId) !== null,
			...reviewClearState(
				{ read: read.current, host: commentsHost ?? undefined },
				customization.resolved,
			),
		}),
	);
	function request(event: Event): void {
		const id = (event as RibbonCommandRequestEvent).detail.id;
		const proofed = runReviewProofing(id, {
			providers: customization.resolved.proofing,
			host: () => commentsHost,
			editable: editor?.editable ?? false,
			translate: t,
			origin: event.currentTarget as Element,
		});
		if (proofed) {
			return;
		}
		if (
			runReviewClearCommand(id, {
				read: readController,
				host: commentsHost ?? undefined,
				editable: editor?.editable ?? false,
			})
		) {
			return;
		}
		if (isReviewCommentCommand(id)) {
			const navigation = id === 'review.comments.previous' || id === 'review.comments.next';
			if (commentsHost && (navigation || editor?.editable)) {
				const next = runReviewCommentCommand(id, commentsHost, activeCommentId);
				if (next !== undefined) {
					activeCommentId = next;
				}
			}
			return;
		}
		switch (id) {
			case 'review.proofing.spelling':
				onspellcheckchange?.(!spellCheck);
				break;
			case 'review.accessibility.check':
				togglePane();
				break;
			case 'review.language.language':
				onlanguage?.();
				break;
			case 'review.compare.compare':
				if (editor?.editable) {
					oncompare?.();
				}
				break;
			case 'review.comments.newComment':
				chromeUi?.toggleComments(true);
				break;
			case 'review.comments.showComments':
				chromeUi?.toggleComments();
				break;
		}
	}
</script>

<div class="pptx-svelte-review-shell">
	<pptx-ui-ribbon-section {groups} oncommand-request={request}></pptx-ui-ribbon-section>

	{#if localPane && customization.isPanelVisible('accessibilityPane')}
		<AccessibilityPane {slides} {onnavigate} onclose={() => (localPane = false)} />
	{/if}
</div>

<style>
	.pptx-svelte-review-shell {
		position: relative;
		display: flex;
		align-items: stretch;
		min-width: 0;
	}
</style>
