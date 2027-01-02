<script setup lang="ts">
import { ChevronDown, ChevronRight } from '@lucide/vue';
import {
	NOTES_EQUATION_HINT_ID,
	handleNotesFieldKey,
	isDialogAvailable,
	notesEquationHintKey,
	notesFieldPlaceholderKey,
} from 'ooxml-ui/pptx';
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'pptx-viewer-core';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

import { useResolvedCustomization } from '../composables/useViewerCustomization';
import { useRegion } from '../composables/useViewerRegions';
import NotesToolbar from './NotesToolbar.vue';
import { useNotesEditor } from './useNotesEditor';
import ViewerRegion from './ViewerRegion.vue';

/**
 * NotesPanel - collapsible speaker-notes panel for the Vue editor.
 *
 * Renders below the slide canvas and shows/edits the current slide's speaker
 * notes. Reads the real core fields `PptxSlide.notes` (plain string) and
 * `PptxSlide.notesSegments` (rich runs, when the deck was loaded from a .pptx).
 * The host writes the edited text back to the slide via a history-aware
 * reassignment when `update` is emitted.
 *
 * Rich vs plain
 * -------------
 * The default surface is a contentEditable RICH editor (bold/italic/underline/
 * strikethrough, bullet/numbered lists, indent, hyperlinks), mirroring the
 * React viewer. On a mobile viewport the editor defaults to a plain `<textarea>`
 * so the on-screen keyboard and caret behave (the documented mobile rationale);
 * the toolbar's rich/plain toggle flips between the two on any device. All
 * framework-agnostic logic lives in `pptx-viewer-shared`; this SFC is the view
 * layer and `useNotesEditor` is the thin reactive wiring.
 *
 * Touch / focus correctness
 * -------------------------
 * Both surfaces are UNCONTROLLED: their content is seeded imperatively (when the
 * slide's notes changed elsewhere) and never re-bound while the user types. Rich edits
 * are debounced; plain edits commit on `change` / `blur`. This keeps the host's
 * per-keystroke history-aware reassignment from remounting the field mid-typing,
 * which on mobile would dismiss the keyboard and jump the caret.
 *
 * Props : `{ slide: PptxSlide | undefined }`
 * Emits : `update: [notes: string, segments?: TextSegment[]]` - the new plain-text
 * notes and the rich segments that carry their formatting.
 */
const props = defineProps<{
	slide: PptxSlide | undefined;
	/** The presentation load the slide comes from: notes still typed are not carried into another. */
	deckLoad?: number;
	/**
	 * Whether the notes body is expanded. When false the panel collapses to just
	 * its header strip (React parity: the notes footer is always present below
	 * the canvas, the body toggles). Controlled by the host so the status-bar
	 * Notes button and the header chevron stay in sync.
	 */
	expanded?: boolean;
	/**
	 * True when hosted inside a chrome that already renders its own title +
	 * close button (the mobile `MobileSheet`). Suppresses the internal
	 * collapsible header, since the sheet is already fully open and provides
	 * its own close affordance - avoids a mismatched "Notes" / "Speaker Notes"
	 * double header on mobile.
	 */
	embedded?: boolean;
	/**
	 * The deck's notes master `<p:notesStyle>` (`PptxData.notesMaster.
	 * notesStyle`), when the host has it loaded. Its level-0 font/colour/indent
	 * defaults fill in any gap left by a segment that does not already carry an
	 * explicit value, so an authored deck's notes-text defaults reach this
	 * editor and the printed notes pages instead of a hardcoded look.
	 */
	notesStyle?: PptxTextStyleLevels;
	/** Shows the notes without letting them be changed. */
	readonly?: boolean;
}>();

const emit = defineEmits<{
	/** `slideId`: the slide the notes were typed on. */
	update: [notes: string, segments?: TextSegment[], slideId?: string];
	toggle: [];
}>();

const { t } = useI18n();

// A host `regions.notes` replaces the WHOLE panel, header included (also in
// the mobile sheet). The viewer keeps only the slot: collapsed hides it
// (display:none) while the host stays mounted.
const region = useRegion('notes');
const regionContext = computed(() => region.context(() => undefined));
const regionActive = computed(() => Boolean(region.renderer.value && regionContext.value));

const hasSlide = computed<boolean>(() => props.slide !== undefined);

const {
	richEditorRef,
	textareaRef,
	isRichEnabled,
	onRichInput,
	onRichBlur,
	inlineCommand,
	paragraphCommand,
	onRichKeydown,
	onEditorClick,
	insertLink,
	onPlainInput,
	onPlainCommit,
	toggleRich,
	printNotes,
} = useNotesEditor(
	() => props.slide,
	(notes, segments, slideId) => {
		if (!props.readonly) {
			emit('update', notes, segments, slideId);
		}
	},
	() => props.notesStyle,
	() => props.deckLoad,
);

/**
 * Show the rich surface only when a slide is selected; with no slide we fall
 * back to the disabled plain textarea (its "No slide selected" placeholder).
 */
const showRich = computed<boolean>(() => hasSlide.value && isRichEnabled.value);

const customization = useResolvedCustomization();
const equationHint = computed(() =>
	notesEquationHintKey(
		props.slide?.notesSegments,
		showRich.value,
		!props.readonly,
		isDialogAvailable(customization.value, 'equation'),
	),
);
const describedBy = computed(() => (equationHint.value ? NOTES_EQUATION_HINT_ID : undefined));

const collapsed = computed<boolean>(() => !(props.expanded ?? false));

function toggle(): void {
	emit('toggle');
}
</script>

<template>
	<section
		data-pptx-chrome="notes"
		class="pptx-vue-notes-panel flex flex-col border-t border-border/60 bg-background"
		:data-collapsed="collapsed"
		:style="regionActive ? { height: embedded ? '14rem' : '10rem' } : undefined"
		v-show="!regionActive || embedded || !collapsed"
	>
		<ViewerRegion
			v-if="region.renderer.value && regionContext"
			:renderer="region.renderer.value"
			:context="regionContext"
		/>
		<button
			v-else-if="!embedded"
			type="button"
			data-pptx-chrome="notes-header"
			class="pptx-vue-notes-header flex w-full items-center justify-between px-3 py-2 text-left text-[0.8125rem] font-semibold text-muted-foreground transition-colors hover:bg-accent/30 hover:text-foreground"
			:aria-expanded="!collapsed"
			@click="toggle"
		>
			<span class="pptx-vue-notes-title select-none">{{ t('pptx.notes.title') }}</span>
			<component
				:is="collapsed ? ChevronRight : ChevronDown"
				class="pptx-vue-notes-chevron h-3.5 w-3.5 text-muted-foreground"
				aria-hidden="true"
			/>
		</button>

		<div
			v-if="!regionActive"
			v-show="!collapsed"
			id="slide-notes-content"
			class="pptx-vue-notes-body px-3 pb-3"
		>
			<NotesToolbar
				v-if="hasSlide && !readonly"
				:is-rich-enabled="isRichEnabled"
				@inline="inlineCommand"
				@paragraph="paragraphCommand"
				@insert-link="insertLink"
				@print="printNotes"
				@toggle-rich="toggleRich"
			/>

			<!-- Rich contentEditable surface (desktop default). Seeded imperatively
			     via innerHTML built by the shared sanitising serialiser. -->
			<div
				v-show="showRich"
				ref="richEditorRef"
				:contenteditable="showRich && !readonly"
				:aria-readonly="readonly || undefined"
				role="textbox"
				aria-multiline="true"
				:aria-label="t('pptx.presenter.speakerNotes')"
				:aria-describedby="describedBy"
				class="pptx-vue-notes-rich box-border min-h-20 w-full resize-y overflow-auto whitespace-pre-wrap rounded-md border border-border/50 bg-muted/60 p-2 text-[0.8125rem] leading-relaxed text-foreground focus:border-primary/50 focus:outline-none focus:ring-1 focus:ring-primary/30"
				@input="onRichInput"
				@keydown="onRichKeydown"
				@blur="onRichBlur"
				@click="onEditorClick"
			/>

			<!-- Plain textarea fallback (mobile default / toggle / no slide). -->
			<textarea
				v-show="!showRich"
				ref="textareaRef"
				name="slide-notes"
				class="pptx-vue-notes-textarea box-border min-h-20 w-full resize-y rounded-md border border-border/50 bg-muted/60 p-2 text-[0.8125rem] leading-relaxed text-foreground transition-colors placeholder:text-muted-foreground focus:border-primary/50 focus:outline-none focus:ring-1 focus:ring-primary/30 disabled:cursor-not-allowed disabled:opacity-60"
				:disabled="!hasSlide"
				:readonly="readonly"
				:placeholder="t(notesFieldPlaceholderKey(hasSlide, !readonly))"
				:aria-label="t('pptx.presenter.speakerNotes')"
				:aria-describedby="describedBy"
				spellcheck="true"
				@input="onPlainInput"
				@change="onPlainCommit"
				@blur="onPlainCommit"
				@keydown="handleNotesFieldKey($event)"
			/>
			<p v-if="equationHint" :id="describedBy" class="mt-1 text-[10px] text-muted-foreground">
				{{ t(equationHint) }}
			</p>
		</div>
	</section>
</template>
