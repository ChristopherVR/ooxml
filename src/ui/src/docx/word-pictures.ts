import {
	clipboardPictureLimit,
	wordClipboardPicture,
	wordClipboardPictures,
	type InlineImage,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import { Plugin, PluginKey } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { fitPicture, newPicturePartName, readBytes } from './picture-commands';
import { pictureFiles } from './picture-drop';

interface PictureHost {
	view(): EditorView | undefined;
	contentWidth(): number;
	newMediaPartName?(type: string): string;
	stageMedia?(name: string, part: PendingMediaPart): void;
}

const key = new PluginKey('wordClipboardPictures');

/** Re-pasting with a different formatting choice reuses the first paste's media. */
export function stageWordPictures(view: EditorView, html: string, fallback?: Uint8Array) {
	const stage = key.get(view.state)?.spec.stage as
		| ((html: string, fallback?: Uint8Array) => (InlineImage | undefined)[])
		| undefined;
	return stage?.(html, fallback);
}

/** Stage each image before the single text-and-picture transaction. The media
 * host supplies the same package names and collaboration transport as Insert. */
export function wordPicturesPlugin(
	host: PictureHost,
	pending: Map<string, PendingMediaPart>,
	paste: (view: EditorView, html: string, text: string, fallback?: Uint8Array) => void,
): Plugin {
	let serial = 0;
	return new Plugin({
		key,
		stage(html: string, fallback?: Uint8Array) {
			const sources = wordClipboardPictures(html);
			let remaining = clipboardPictureLimit;
			return sources.map((source, index) => {
				if (index >= 128 || remaining <= 0) return;
				const image = wordClipboardPicture(source, sources.length === 1 ? fallback : undefined);
				if (!image || image.bytes.length > remaining) return;
				remaining -= image.bytes.length;
				const partName = host.newMediaPartName?.(image.type) ?? newPicturePartName(image.type);
				const part = { bytes: image.bytes, contentType: image.type };
				host.stageMedia?.(partName, part);
				pending.set(partName, part);
				return {
					relId: '',
					partName,
					contentType: image.type,
					...fitPicture(image.width, image.height, host.contentWidth()),
				};
			});
		},
		props: {
			handleDOMEvents: {
				paste(view, event) {
					const generation = ++serial;
					const data = event.clipboardData;
					if (!view.editable || !data || host.view() !== view) return false;
					const html = data.getData('text/html');
					const sources = wordClipboardPictures(html);
					if (!sources.length) return false;
					const text = data.getData('text/plain');
					const files = pictureFiles(data);
					const file = sources.length === 1 && files.length === 1 ? files[0] : undefined;
					if (file && file.size <= clipboardPictureLimit && !/^data:/i.test(sources[0]!)) {
						event.preventDefault();
						const { doc, selection } = view.state;
						void readBytes(file)
							.catch(() => undefined)
							.then((bytes) => {
								if (
									serial !== generation ||
									view.isDestroyed ||
									!view.editable ||
									host.view() !== view ||
									view.state.doc !== doc ||
									!selection.eq(view.state.selection) ||
									!view.hasFocus()
								)
									return;
								paste(view, html, text, bytes);
							});
						return true;
					}
					if (!sources.some((source) => /^data:image\//i.test(source))) return false;
					event.preventDefault();
					paste(view, html, text);
					return true;
				},
			},
		},
	});
}
