// Compatibility exports: document operations live in ooxml-core.
import {
	captureDeckSaveOptions,
	saveDeckWithPassword as saveDeckThroughPlan,
} from 'ooxml-core/pptx/editor/render/deck-save-encryption';
import type {
	DeckSaveIntent,
	DeckSaveOptions,
	DeckSaveSerializer,
} from 'ooxml-core/pptx/editor/render/deck-save-encryption';
import type { PptxHandler, PptxSlide } from 'ooxml-core/pptx';

import { rememberSaveWarnings } from './compatibility-warning-toasts';
import { withPendingNotes } from './notes/pending-notes';
import { settleThemeWrites } from './theme-history';
import { legacyPresentationAudio } from './legacy-audio';
import {
	presentationOutputFormats,
	presentationCopies,
	presentationMacroSave,
	presentationProjects,
} from './vba-save';

export {
	planDeckSave,
	recoverySnapshotIntent,
	isEncryptedDeckBytes,
} from 'ooxml-core/pptx/editor/render/deck-save-encryption';
export type {
	DeckSaveSerializer,
	DeckSaveOptions,
	DeckSavePurpose,
	DeckSaveIntent,
	DeckSavePlan,
} from 'ooxml-core/pptx/editor/render/deck-save-encryption';

/**
 * The core's `saveDeckWithPassword` (the shared `planDeckSave` decision: a captured password means
 * `saveEncrypted`, never `save`), once every theme part write queued on `serializer` has landed.
 * Every binding's save, export, autosave and recovery snapshot comes through here, so none of them
 * can write a theme an undo or a Design gallery pick is still replacing (`render/theme-history`).
 * Speaker notes that are still being typed go into the bytes (`render/notes/pending-notes`).
 */
export async function saveDeckWithPassword(
	serializer: DeckSaveSerializer &
		Partial<
			Pick<
				PptxHandler,
				| 'getPresentationFormat'
				| 'getPresentationRevision'
				| 'getVbaDescriptor'
				| 'requiresPresentationCopy'
				| 'getCompatibilityWarnings'
				| 'markCompatibilityWarningsRead'
			>
		>,
	slides: PptxSlide[],
	options: DeckSaveOptions | undefined,
	intent: DeckSaveIntent | string | null | undefined,
): Promise<Uint8Array> {
	// Read now: while the save waits, the field may report the edit and the editor replace the slide.
	slides = withPendingNotes(slides);
	const packageRevision = serializer.getPresentationRevision?.();
	const project = presentationProjects.get(serializer);
	const revision = project?.revision;
	const changed = () =>
		packageRevision !== serializer.getPresentationRevision?.() ||
		project !== presentationProjects.get(serializer) ||
		revision !== project?.revision;
	options = captureDeckSaveOptions(options);
	if (intent && typeof intent === 'object') intent = { ...intent };
	await settleThemeWrites(serializer);
	if (changed()) throw new Error('The presentation changed before saving.');
	const recovery = typeof intent === 'object' && intent?.purpose === 'recovery-snapshot';
	const source = serializer.getVbaDescriptor?.();
	const prepared = await presentationMacroSave(serializer, options, recovery);
	if (changed()) throw new Error('The presentation changed while preparing its VBA project.');
	const output =
		prepared?.outputFormat === 'ppt' && !prepared.pptAudioToWav
			? { ...prepared, pptAudioToWav: legacyPresentationAudio }
			: prepared;
	const bytes = await saveDeckThroughPlan(serializer, slides, output, intent);
	if (changed()) throw new Error('The presentation changed while saving.');
	// Only a look: a host that asks for the bytes shows no notice, so nobody has been told yet.
	const warnings = serializer.getCompatibilityWarnings?.({ peek: true }) ?? [];
	if (!recovery) rememberSaveWarnings(serializer, bytes, warnings);
	const format = prepared?.outputFormat ?? serializer.getPresentationFormat?.() ?? project?.format;
	if (format) presentationOutputFormats.set(bytes, format);
	if (
		serializer.requiresPresentationCopy?.() ||
		(format === 'ppt' && warnings.some((warning) => warning.severity === 'warning')) ||
		project?.copyOnly ||
		project?.untrusted ||
		source?.suspicious ||
		((project?.hasProject || project?.macroEnabled || source?.macroEnabled) &&
			!format?.endsWith('m'))
	)
		presentationCopies.add(bytes);
	return bytes;
}
