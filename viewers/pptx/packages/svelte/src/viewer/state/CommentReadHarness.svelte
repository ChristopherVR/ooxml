<script lang="ts">
	/** The parts that show the read state, under one viewer; for `comment-read-state.svelte.test.ts`. */
	import { DEFAULT_VIEWER_OPTIONS } from 'ooxml-ui/pptx';
	import type { ResolvedCustomization } from 'ooxml-ui/pptx';

	import CommentMarkersOverlay from '../components/CommentMarkersOverlay.svelte';
	import ReviewCommentsPanel from '../components/ribbon/review/ReviewCommentsPanel.svelte';
	import ReviewTab from '../components/ribbon/review/ReviewTab.svelte';
	import ThumbnailRail from '../components/ThumbnailRail.svelte';
	import type { EditorState } from '../editor/editor-state.svelte';
	import { provideCommentRead } from './comment-read-state.svelte';
	import type { CommentReadRootInput } from './comment-read-state.svelte';

	const { editor, customization }: { editor: EditorState; customization: ResolvedCustomization } =
		$props();
	let root = $state<HTMLElement>();
	provideCommentRead({
		vm: {
			get editor() {
				return editor;
			},
			viewerMode: 'present',
			parityUi: {},
			optionsState: { options: DEFAULT_VIEWER_OPTIONS },
		} as unknown as CommentReadRootInput['vm'],
		customization: () => customization,
		root: () => root,
		translate: (key) => key,
	});
	const canvasSize = { width: 960, height: 540 };
	const comments = $derived(editor.slides[0]?.comments ?? []);
</script>

<div bind:this={root}>
	<ReviewTab {editor} slides={editor.slides} onnavigate={() => {}} />
	<ReviewCommentsPanel {editor} />
	<CommentMarkersOverlay {comments} {canvasSize} />
	<ThumbnailRail
		slides={editor.slides}
		{canvasSize}
		mediaDataUrls={new Map()}
		current={0}
		onselect={() => {}}
	/>
</div>
