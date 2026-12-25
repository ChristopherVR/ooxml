// @vitest-environment jsdom
// A host that shows another file changes `storage` and `fileName` in one render, and loads the bytes
// once it has them: until then the old file stays open, and nothing of it may be stored in the place
// of the new one.
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { createDocument, saveDocx } from '../../core/src/index';
import type { DocxEditorElement } from 'docx-web-component';
import type { DocumentStorage } from 'ooxml-core/embedding';
import { mountEditor, type EditorProps } from './index';
import { WordEditor as ReactEditor } from './react';

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
/** Longer than an edit waits for being saved by itself. */
const LONG_MS = 3_000;
const SLOW = { timeout: 12_000, interval: 50 };
const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/** A file that others can change, as far as the editor sees it: who follows it and what is stored. */
function liveFile() {
	const saves: Uint8Array[] = [];
	let followers = 0;
	const storage: DocumentStorage = {
		save: async (bytes) => void saves.push(bytes),
		live: {
			watch() {
				followers += 1;
				return () => void (followers -= 1);
			},
			pull: async () => undefined,
		},
	};
	return { storage, saves, followers: () => followers };
}

const ways = {
	React(host: HTMLElement) {
		const root = createRoot(host);
		return {
			render: (props: EditorProps) => act(() => root.render(createElement(ReactEditor, props))),
			destroy: () => act(() => root.unmount()),
		};
	},
	vanilla(host: HTMLElement) {
		const binding = mountEditor(host, {});
		return {
			render: (props: EditorProps) => binding.update(props),
			destroy: () => binding.destroy(),
		};
	},
};

beforeEach(() => (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});

it.each(Object.entries(ways))(
	'%s: stores nothing of the open file in the next one, whether that opens or not',
	async (_name, mount) => {
		const bytes = await saveDocx(createDocument());
		const [first, broken, next] = [liveFile(), liveFile(), liveFile()];
		const host = document.body.appendChild(document.createElement('div'));
		const binding = mount(host);
		const show = (fileName: string, { storage }: ReturnType<typeof liveFile>) =>
			binding.render({ fileName, storage });
		show('First.docx', first);
		const editor = host.querySelector('docx-editor') as DocxEditorElement;
		await editor.load(bytes, 'First.docx');
		await vi.waitFor(() => expect(first.followers()).toBe(1), SLOW);
		const type = () => {
			const { view } = editor as unknown as {
				view: {
					state: { tr: { insertText(text: string, at: number): unknown } };
					dispatch(tr: unknown): void;
				};
			};
			view.dispatch(view.state.tr.insertText('mine ', 1));
		};

		type();
		show('Broken.docx', broken);
		await pause(LONG_MS);
		expect([broken.followers(), broken.saves.length]).toEqual([0, 0]);
		await expect(editor.load(new Uint8Array([1, 2, 3]), 'Broken.docx')).rejects.toBeInstanceOf(
			Error,
		);
		type();
		await pause(LONG_MS);
		expect([broken.followers(), broken.saves.length, first.saves.length]).toEqual([0, 0, 0]);

		show('Next.docx', next);
		await editor.load(bytes, 'Next.docx');
		await vi.waitFor(() => expect(next.followers()).toBe(1), SLOW);
		expect(next.saves).toHaveLength(0);
		type();
		await vi.waitFor(() => expect(next.saves).toHaveLength(1), SLOW);
		binding.destroy();
		expect(next.followers()).toBe(0);
	},
	60_000,
);
