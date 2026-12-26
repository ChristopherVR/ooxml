<script setup lang="ts">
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
import type { RibbonCommandRequestEvent, ReviewCommentsHost } from 'ooxml-ui/pptx';
import { computed, onBeforeUnmount, onMounted, ref } from 'vue';
import { useI18n } from 'vue-i18n';

import { useCommentRead, useCommentReadController } from '../../composables/useCommentReadState';
import { useResolvedCustomization } from '../../composables/useViewerCustomization';

interface Props {
	canEdit: boolean;
	spellCheckEnabled: boolean;
	onSetSpellCheckEnabled: (enabled: boolean) => void;
	onToggleComments?: (ensureOpen?: boolean) => void;
	isCommentsPanelOpen?: boolean;
	slideCommentCount?: number;
	/** Previous / Next / Delete on the deck's comments (absent: those stay disabled). */
	commentsHost?: ReviewCommentsHost;
	onCompare?: () => void;
	onOpenAccessibilityCheck?: () => void;
	onSetLanguage?: () => void;
}

const props = defineProps<Props>();

const { t } = useI18n();
const customization = useResolvedCustomization();
const read = useCommentReadController();
const readState = useCommentRead();
const activeCommentId = ref<string | null>(null);
let stopTracking: (() => void) | undefined;
onMounted(() => {
	stopTracking = trackActiveComment(document, (id) => {
		activeCommentId.value = id;
	});
});
onBeforeUnmount(() => stopTracking?.());
const groups = computed(() => {
	const host = props.commentsHost;
	const slides = host?.slides() ?? [];
	const counts = commentCounts(slides, host?.currentSlide() ?? 0);
	return buildReviewRibbon(t, {
		editable: props.canEdit,
		spellCheck: props.spellCheckEnabled,
		proofing: customization.value.proofing,
		canAccessibility: Boolean(props.onOpenAccessibilityCheck),
		canLanguage: Boolean(props.onSetLanguage),
		canCompare: Boolean(props.onCompare),
		canComments: Boolean(props.onToggleComments),
		commentsOpen: props.isCommentsPanelOpen,
		commentCount: props.slideCommentCount,
		totalCommentCount: counts.total,
		canNavigateComments: Boolean(host),
		// A comment deleted elsewhere is no longer current.
		hasActiveComment: findCommentLocation(slides, activeCommentId.value) !== null,
		...reviewClearState({ read: readState.value, host }, customization.value),
	});
});
function request(event: Event): void {
	const id = (event as RibbonCommandRequestEvent).detail.id;
	const proofed = runReviewProofing(id, {
		providers: customization.value.proofing,
		host: () => props.commentsHost,
		editable: props.canEdit,
		translate: (key) => t(key),
		origin: event.currentTarget as Element,
	});
	if (proofed) {
		return;
	}
	if (runReviewClearCommand(id, { read, host: props.commentsHost, editable: props.canEdit })) {
		return;
	}
	if (isReviewCommentCommand(id)) {
		const navigation = id === 'review.comments.previous' || id === 'review.comments.next';
		if (props.commentsHost && (navigation || props.canEdit)) {
			const next = runReviewCommentCommand(id, props.commentsHost, activeCommentId.value);
			if (next !== undefined) {
				activeCommentId.value = next;
			}
		}
		return;
	}
	switch (id) {
		case 'review.proofing.spelling':
			props.onSetSpellCheckEnabled(!props.spellCheckEnabled);
			break;
		case 'review.accessibility.check':
			props.onOpenAccessibilityCheck?.();
			break;
		case 'review.language.language':
			props.onSetLanguage?.();
			break;
		case 'review.compare.compare':
			if (props.canEdit) {
				props.onCompare?.();
			}
			break;
		case 'review.comments.newComment':
			props.onToggleComments?.(true);
			break;
		case 'review.comments.showComments':
			props.onToggleComments?.();
			break;
	}
}
</script>
<template><pptx-ui-ribbon-section :groups.prop="groups" @command-request="request" /></template>
