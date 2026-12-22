/**
 * Opens the editor of a tab. `mount(editable)` resolves with the editor once the whole document is
 * there, but may hand it to `editable` earlier, when the first slides of a long presentation can be
 * edited. From the first of the two on, `shown` has removed the "Opening" notice and edits count
 * (`session.loading` is over), with the read-only state of a connected file already applied.
 *
 * The returned promise is the session's `ready`: it waits for the whole document. An edited
 * presentation whose load failed resolves too, marked `incomplete`; any other failure rejects
 * after `discard`, and so does a tab closed meanwhile, as an abort.
 */
export function openEditor(session, { mount, readOnly, shown, discard }) {
	let entering;
	const enter = (editor, early) =>
		(entering ??= (async () => {
			session.editor = editor;
			session.cloudReadOnly = await readOnly();
			if (session.closed) return;
			editor.setCloudReadOnly?.(session.cloudReadOnly);
			session.loading = false;
			shown(early);
		})());
	const open = async () => {
		try {
			// A failure to enter early rejects below, with the whole document.
			const editor = await mount((early) => void enter(early, true).catch(() => {}));
			await enter(editor, false);
			session.incomplete = Boolean(editor.incomplete?.());
		} catch (error) {
			if (!session.closed) {
				discard();
				throw error;
			}
		}
		if (session.closed) {
			// The editor may have arrived after its tab had gone.
			discard();
			throw new DOMException('The document was closed.', 'AbortError');
		}
		return session;
	};
	return open();
}
