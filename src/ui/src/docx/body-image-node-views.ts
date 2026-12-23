import type { EditorCore } from './editor-core';
import { imageNodeView } from './image-media';
import { openSignDialog, signedLineOverlay } from './signature-signing';

/** What a picture that is a signature line shows and does, in the body as in headers and footers. */
export const signatureLineViews = (core: EditorCore) => ({
	signedLine: (spec: string) => signedLineOverlay(core, spec),
	signLine: (spec: string) => void openSignDialog(core, spec),
});

export function bodyImageNodeViews(core: EditorCore) {
	return {
		image: imageNodeView(core.imageMedia, {
			editPicture: (pos) => core.inserts.pictureDialog.open(pos),
			editChart: () => core.formatDialogs.open('chartData'),
			maxWidth: () => core.contentWidth(),
			theme: () => core.model.theme,
			model: () => core.model,
			locale: () => core.locale,
			...signatureLineViews(core),
		}),
	};
}
