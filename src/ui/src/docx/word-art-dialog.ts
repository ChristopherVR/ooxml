// Insert > WordArt: the dialog for new WordArt and for the selected one, whoever made it.
import type { EditorView } from 'prosemirror-view';
import { diagramColorTheme, type DocumentModel } from 'ooxml-core/docx';
import type { WordArtDocument } from 'ooxml-core/docx/ui';
import { pickWordArt } from '../form/word-art-picker';
import { refusesDrawingChange } from './drawing-refusal';
import { translate, type LocalizationKey } from './localization';
import { insertTextBox } from './text-box-commands';
import { mergeWordArt, selectedWordArt, wordArtNow } from './word-art-selection';

export interface WordArtDialogHost {
	parent: HTMLElement;
	locale: Parameters<typeof translate>[0];
	document: WordArtDocument & Pick<DocumentModel, 'protection'>;
	/** The editor in use, which can be another one once the dialog closes. */
	view(): EditorView | undefined;
	/** Only the selected WordArt is edited: nothing new is inserted. */
	edit: boolean;
}

export async function openWordArtDialog(host: WordArtDialogHost): Promise<void> {
	const view = host.view();
	if (!view?.editable) return;
	const t = (label: LocalizationKey) => translate(host.locale, label);
	const current = selectedWordArt(view.state, host.document);
	if (host.edit && !current) return;
	if (current && refusesDrawingChange(view, current.pos, host.document.protection, host.locale))
		return;
	const selected = await pickWordArt(
		host.parent,
		{
			heading: t('WordArt'),
			text: t('WordArt text'),
			placeholder: t('Your text here'),
			style: (index) => `${t('WordArt style')} ${index}`,
			transform: t('Transform'),
			preview: t('Preview'),
			locale: host.locale,
			confirm: current ? t('OK') : t('Insert'),
			cancel: t('Cancel'),
			close: t('Close'),
		},
		current && { text: current.text, style: current.style },
		diagramColorTheme(host.document.theme),
	);
	if (!selected || host.view() !== view || !view.editable) return;
	if (current) {
		const now = wordArtNow(view.state, current, host.document);
		now?.apply(view, now === current ? selected : mergeWordArt(now, current, selected));
		return;
	}
	insertTextBox(view, {
		lines: [selected.text],
		widthPx: Math.min(550, Math.max(180, selected.text.length * 22 + 26)),
		heightPx: selected.style.warp ? 115 : 70,
		border: false,
		wordArt: selected.style,
	});
}
