// Collaboration and the assistant beside a mounted editor, framework-neutral: the controllers of
// `ooxml-ui/bindings/collaboration` and `/assistant` with Excel's options and format. React, Vue,
// Solid and Angular use the kit's hooks; vanilla and Svelte use these.
import { attachState, createStateStore } from 'ooxml-ui/bindings';
import {
	createEditorAssistant,
	type EditorAssistant,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import {
	createEditorCollaboration,
	type EditorCollaboration,
	type FollowController,
} from 'ooxml-ui/bindings/collaboration';
import type { XlsxCollaborationOptions, XlsxEditorElement } from 'xlsx-web-component';

/** The followable handle behind each mounted binding and its element. */
const mounts = new WeakMap<object, object>();

/**
 * Registers a mounted binding. Call the result first on teardown: whoever follows the binding or
 * its element lets go before the room is left. The kit keeps the join of an editor that left as it
 * was unmounted, but a destroyed binding still has its element, so without this its followers would
 * say `mounted` and hold its pending edits for good.
 */
export function trackMount(binding: { readonly element: XlsxEditorElement }): () => void {
	const { element } = binding;
	const store = createStateStore<XlsxEditorElement, true>({ read: () => true });
	let mounted = true;
	const handle = attachState(
		{
			get element() {
				return mounted ? element : undefined;
			},
		},
		store,
	);
	mounts.set(binding, handle).set(element, handle);
	store.attach(element);
	return () => {
		mounted = false;
		store.detach();
	};
}

/** Makes `follow` take a binding or a mounted element and notice when it is destroyed. */
function followMounts<C extends FollowController<unknown>>(controller: C): C {
	const { follow } = controller;
	return Object.assign(controller, {
		follow: (target: unknown) => follow(mounts.get(target as object) ?? target),
	});
}

/**
 * Collaboration for the host's own Share button, status and people list, without a framework.
 * Point it at what `mountEditor` returned, or at an `<xlsx-editor>` element, with `follow`; call
 * `follow` again after mounting another editor and it joins the same room. `release` stops
 * following and leaves the room open; `leave` leaves it.
 *
 * ```ts
 * const sharing = createExcelCollaboration();
 * sharing.follow(editor);
 * sharing.subscribe(() => render(sharing.getSnapshot()));
 * await sharing.join({ roomId: 'budget', serverUrl });
 * ```
 */
export function createExcelCollaboration(): EditorCollaboration<XlsxCollaborationOptions> {
	return followMounts(createEditorCollaboration<XlsxCollaborationOptions>());
}

/**
 * The bring-your-own assistant of one editor, without a framework: send `describe()` to your
 * model, hand its tool calls to `call()` and show `getSnapshot().pending` for a person to
 * `approve` or `reject`. Follows like `createExcelCollaboration`; `release` rejects what is
 * pending. An approved edit opens the changed workbook, so undo history and selection are lost.
 */
export function createExcelAssistant(options?: EditorAssistantOptions): EditorAssistant {
	return followMounts(createEditorAssistant('xlsx', options));
}
