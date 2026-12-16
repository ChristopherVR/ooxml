// The Find dialog's Find In list: it limits Find, Replace and the count to one story, and lists
// only the stories the document has (Main Document always), by Word's names.
import type { FindScope, SearchController } from './search-controller';
import { scopeLabel } from './search-panel-options';
import type { EditorLocale } from './localization';

export interface ScopePicker {
	/** The labelled list, hidden when Find searches the body only. */
	readonly element: HTMLLabelElement;
	readonly select: HTMLSelectElement;
	/** Lists the document's stories again (in the locale) and shows the controller's choice. */
	sync(): void;
}

export function createScopePicker(
	controller: SearchController,
	locale: () => EditorLocale,
	enabled: boolean,
): ScopePicker {
	const element = document.createElement('label');
	element.textContent = 'Find in';
	const select = document.createElement('select');
	select.className = 'dve-search-scope';
	select.setAttribute('aria-label', 'Find in');
	element.append(select);
	element.hidden = !enabled;
	let signature = '';
	return {
		element,
		select,
		sync() {
			if (!enabled) return;
			const scopes: FindScope[] = ['all', ...controller.scopes()];
			// A story the document no longer has falls back to the entire document.
			if (!scopes.includes(controller.status.scope)) controller.setScope('all');
			const next = `${locale()}|${scopes.join(',')}`;
			if (next !== signature) {
				signature = next;
				select.replaceChildren(
					...scopes.map((scope) => {
						const option = document.createElement('option');
						option.value = scope;
						option.textContent = scopeLabel(locale(), scope);
						return option;
					}),
				);
			}
			select.value = controller.status.scope;
		},
	};
}
