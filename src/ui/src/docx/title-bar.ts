import { defineSearchField, defineSwitch, defineTitleBar } from '../controls-chrome';
import type { OfficeTitleBarCommand } from '../controls';
import type { OfficeTitleBarAutosave, OfficeUiTitleBar } from '../chrome/title-bar';
import { createQuickAccessToolbar, type QuickAccessPreferences } from '../chrome/quick-access';
import { translateUiText } from './localization';
import { inHostHiddenTab } from '../embedding/host-ribbon-tabs';
import type { FileCommand } from './file-commands';
import { tabButtons } from './ribbon-tab-api';

export type SaveState = 'saved' | 'dirty' | 'saving' | 'saved-local';

export interface TitleBarHandlers {
	fileCommand(command: FileCommand): void;
	history(key: 'undo' | 'redo'): void;
	/** The AutoSave switch, there with `setLive`. */
	autosave(isEnabled: boolean): void;
	/** The ribbon root, searched by the "Tell me" box for runnable commands. */
	ribbon(): HTMLElement | undefined;
}

/** What the bar shows for a document with live changes. */
export interface LiveTitle {
	autosave: OfficeTitleBarAutosave;
	/** Stands where the save state does, but while the user's own save runs. */
	status?: string;
	isWorking?: boolean;
}

export interface TitleBar {
	element: HTMLElement;
	quickAccessRow: HTMLElement;
	setFileName(name: string): void;
	/** `detail` replaces the state's text while saving (the progress of an upload). */
	setSaveState(state: SaveState, detail?: string): void;
	setLive(live: LiveTitle | undefined): void;
	setReadOnly(readOnly: boolean): void;
	/** Redraws every label after the editor locale changed. */
	relocalize(): void;
}

const SAVE_STATE_TEXT: Record<SaveState, string> = {
	saved: 'Saved',
	dirty: 'Unsaved changes',
	saving: 'Saving…',
	'saved-local': 'Saved to this PC',
};

/**
 * Ribbon commands the "Tell me" box can run: every labelled, enabled button or select, except in a
 * tab the host removed (`customization.ribbon.hiddenTabs`).
 */
function ribbonCommands(ribbon: HTMLElement): { label: string; control: HTMLElement }[] {
	const seen = new Set<string>();
	const commands: { label: string; control: HTMLElement }[] = [];
	for (const control of ribbon.querySelectorAll<HTMLElement>(
		'.ribbon-panel button[aria-label]:not([data-dve-hidden]), .ribbon-panel select[aria-label]:not([data-dve-hidden])',
	)) {
		const label = control.getAttribute('aria-label')!;
		if (seen.has(label) || inHostHiddenTab(control)) continue;
		seen.add(label);
		commands.push({ label, control });
	}
	return commands;
}

/** Shows the ribbon tab holding `control`, then activates (button) or focuses (select) it. */
function runCommand(ribbon: HTMLElement, control: HTMLElement): void {
	const panel = control.closest<HTMLElement>('.ribbon-panel');
	const tab =
		panel && tabButtons(ribbon).find((button) => button.dataset.tab === panel.dataset.ribbonTab);
	tab?.click();
	if (control instanceof HTMLSelectElement) control.focus();
	else (control as HTMLButtonElement).click();
}

/** The most commands the "Tell me" list shows. */
const TELL_ME_LIMIT = 8;

/**
 * Word-style title bar: quick access toolbar, document name/state and "Tell me". The shared
 * `office-ui-title-bar` draws it from translated state. The editing mode, Comments and Share sit
 * at the right end of the ribbon tab row (ribbon-actions.ts), as in Word 365; the bar's `account`
 * and `collaboration` slots stay free for a host's account and presence.
 */
export function createTitleBar(
	handlers: TitleBarHandlers,
	preferences: QuickAccessPreferences,
): TitleBar {
	// The bar renders a search field and a switch; register them here so this works on every
	// ooxml-ui release, including ones whose defineTitleBar() does not.
	defineSearchField();
	defineSwitch();
	defineTitleBar();
	const element = document.createElement('office-ui-title-bar') as OfficeUiTitleBar;
	element.className = 'dve-titlebar';
	element.setAttribute('mobile-quick-access', '');
	// A host that draws its own document bar hides this one: `docx-editor::part(title-bar)`.
	element.setAttribute('part', 'title-bar');
	// A click on Save or another button leaves the keyboard in the document, as in Word: Ctrl+Z and
	// Ctrl+Y would not reach it from here.
	element.addEventListener('mousedown', (event) => {
		if (event.composedPath().some((target) => target instanceof HTMLButtonElement))
			event.preventDefault();
	});
	const toolbar = createQuickAccessToolbar({
		titleBar: element,
		preferences,
		run(command) {
			if (command.kind === 'history') handlers.history(command.id);
			else handlers.fileCommand(command.id);
		},
	});

	const model = {
		fileName: '',
		saveState: 'saved' as SaveState,
		saveDetail: undefined as string | undefined,
		readOnly: false,
		live: undefined as LiveTitle | undefined,
	};
	/** The "Tell me" matches of the last query, by the id the bar reports back. */
	let found = new Map<string, HTMLElement>();

	const render = () => {
		const t = (text: string) => translateUiText(element, text);
		const prompt = t('Tell me what you want to do');
		const { live } = model;
		const isSaving = model.saveState === 'saving';
		const liveStatus = isSaving ? undefined : live?.status;
		element.state = {
			appMark: 'W',
			fileName: model.fileName,
			status: liveStatus ?? model.saveDetail ?? t(SAVE_STATE_TEXT[model.saveState]),
			tone: isSaving || (liveStatus && live?.isWorking) ? 'saving' : 'idle',
			autosave: live?.autosave,
			quickAccess: toolbar.render(t, (command) => ({
				disabled: command.kind === 'history' && model.readOnly,
			})),
			search: {
				placeholder: prompt,
				label: prompt,
				heading: prompt,
				empty: t('No matching commands'),
				match(query) {
					const ribbon = handlers.ribbon();
					const needle = query.trim().toLocaleLowerCase();
					found = new Map();
					if (!ribbon || !needle) return [];
					const matches: OfficeTitleBarCommand[] = [];
					for (const { label, control } of ribbonCommands(ribbon)) {
						if ((control as HTMLButtonElement).disabled) continue;
						if (!label.toLocaleLowerCase().includes(needle)) continue;
						found.set(label, control);
						matches.push({ id: label, label });
						if (matches.length === TELL_ME_LIMIT) break;
					}
					return matches;
				},
			},
		};
	};

	element.addEventListener('office-command-search', (event) => {
		const { command } = (event as CustomEvent<{ command?: string }>).detail;
		const control = command ? found.get(command) : undefined;
		const ribbon = handlers.ribbon();
		if (control && ribbon) runCommand(ribbon, control);
	});

	element.addEventListener('office-autosave-toggle', () => {
		if (model.live) handlers.autosave(!model.live.autosave.enabled);
	});

	render();
	return {
		element,
		quickAccessRow: toolbar.row,
		setFileName(value) {
			model.fileName = value;
			render();
		},
		setSaveState(value, detail) {
			model.saveState = value;
			model.saveDetail = value === 'saving' ? detail : undefined;
			render();
		},
		setLive(live) {
			model.live = live;
			render();
		},
		setReadOnly(readOnly) {
			model.readOnly = readOnly;
			render();
		},
		relocalize: render,
	};
}
