import type { PptxDeckOutline, PptxHandler } from 'ooxml-core/pptx';

import { applyInlineTextDraft, pendingInlineDraft } from '../render/autosave-inline-draft';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import { withPendingNotes } from '../render/notes/pending-notes';
import { sessionFor, toBytes, writeSessionEdits } from '../render/session-record';
import { decodeEdits, encodeEdits, sameSettings } from './progressive-edits';
import type { ProgressiveOpenHost } from './progressive-open-session';

/**
 * A short-lived extension of an existing tab session. There is no partial file, no call to Save
 * and no new storage for a host that has not chosen session restore. The incomplete editor keeps
 * it until the deck is replaced. A successful load hands recovery back to ordinary AutoRecover.
 */
export function progressiveRecovery(
	source: unknown,
	handler: PptxHandler,
	host: ProgressiveOpenHost,
	controller: ProgressiveDeckController,
	outline: PptxDeckOutline | undefined,
	width: number,
	height: number,
) {
	const bytes = toBytes(source);
	const vba = handler.getVbaDescriptor?.();
	if (
		!host.sessionRecovery ||
		!host.copy ||
		!outline ||
		!bytes ||
		outline.slides.length !== controller.getSnapshot().total ||
		bytes[0] !== 80 ||
		bytes[1] !== 75 ||
		vba?.hasProject ||
		vba?.macroEnabled ||
		vba?.suspicious
	)
		return;
	const link = sessionFor(source);
	const draft =
		link?.progressive && host.sessionRecovery()
			? decodeEdits({ version: link.version, outline, width, height }, link.progressive)
			: undefined;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let stopped = false;
	let root: HTMLElement | null | undefined;
	let target: ReturnType<typeof sessionFor>;

	function capture(): void {
		if (timer !== undefined) clearTimeout(timer);
		timer = undefined;
		if (stopped || !host.sessionRecovery?.()) return;
		if (!target || !target.fileName || !outline) return;
		if (host.isBusy?.()) {
			request();
			return;
		}
		try {
			const copy = host.copy!();
			if (copy.storage || copy.intent?.password || copy.intent?.passwordProtected) return;
			const displayed = [...copy.slides];
			let slides = withPendingNotes(displayed);
			const editing = root?.querySelector('[data-inline-editor]');
			const text = editing && slides.map(pendingInlineDraft).find(Boolean);
			if (text) slides = [...applyInlineTextDraft(slides, text)];
			if (
				!host.isEdited() &&
				slides === displayed &&
				!target.progressive &&
				sameSettings(copy.settings, outline.settings)
			)
				return;
			const encoded = encodeEdits(
				{ version: target.version, outline, width, height },
				controller.arrived,
				{
					slides,
					settings: copy.settings,
				},
			);
			if (!encoded) return;
			void writeSessionEdits(
				source,
				target,
				encoded,
				() => (!stopped || controller.getSnapshot().complete) && host.sessionRecovery?.() === true,
			);
		} catch {
			// Recovery is best effort. Keep the previous version if an edit cannot be encoded.
		}
	}

	// Give the binding time to commit the edit. Further keystrokes do not postpone the write.
	function request(): void {
		if (target && !stopped && timer === undefined) timer = setTimeout(capture, 120);
	}

	function watch(editor: HTMLElement | null | undefined): void {
		target = sessionFor(source);
		if (!target) return;
		root = editor;
		root?.addEventListener('input', request, true);
		root?.addEventListener('change', request, true);
		root?.addEventListener('focusout', request, true);
		const unsubscribe = controller.subscribe(() => {
			const { complete, failed, kept } = controller.getSnapshot();
			if (!complete && (!failed || kept)) return;
			stopped = true;
			unsubscribe();
			if (timer !== undefined) clearTimeout(timer);
			root?.removeEventListener('input', request, true);
			root?.removeEventListener('change', request, true);
			root?.removeEventListener('focusout', request, true);
		});
	}

	return { draft, watch, request, capture };
}
