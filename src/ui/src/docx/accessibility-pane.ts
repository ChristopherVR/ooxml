// Review > Check Accessibility: the Accessibility pane. It lists the document's findings in Word's
// three sections (errors, warnings, tips), goes to each and offers the fix where the editor has
// one. The scan is the core's `checkDocumentAccessibility`; this file words and wires it.
import { NodeSelection, type Selection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { readableTextColor } from 'ooxml-core/color';
import {
	checkDocumentAccessibility,
	type AccessibilityIssue,
	type AccessibilityRule,
	type AccessibilitySeverity,
} from 'ooxml-core/docx';
import { findStories, findStoryKey, loadWordTableTools } from 'ooxml-core/docx/ui';
import { selectionPaneFrame } from '../chrome/selection-pane';
import { accessibilitySelection } from './accessibility-targets';
import { boxedIssue, editableBox, takesBoxFix, turnOnBoxHeaderRow } from './accessibility-text-box';
import { runArrange } from './arrange-controller';
import { revealDrawing } from './arrange-pane';
import { describedDrawing, isArrangeDrawing, selectDrawing } from './arrange-selection';
import { currentModel } from './current-model';
import type { EditorCore } from './editor-core';
import { focusView } from './focus-view';
import { applyFontFormat } from './font-format';
import { accessibilityText, type AccessibilityText } from './locales/accessibility';
import { translate } from './localization';
import css from './styles/accessibility-pane.css?raw';
import { tableTabContext, tableTabReason } from './table-tab-context';
import { showTextBox } from './text-box-story-open';

const SECTIONS: readonly [AccessibilitySeverity, AccessibilityText][] = [
	['error', 'Errors ({count})'],
	['warning', 'Warnings ({count})'],
	['tip', 'Tips ({count})'],
];

const MESSAGES: Readonly<Record<AccessibilityRule, AccessibilityText>> = {
	'missing-alt-text': 'Missing alt text: {name}',
	'file-name-alt-text': 'Alt text is a file name: {name}',
	'no-header-row': 'No header row specified: {name}',
	'untitled-content-control': 'Content control without a title: {name}',
	'complex-table': 'Merged, split or nested table cells: {name}',
	'low-contrast': 'Hard-to-read text contrast: {name}',
	'no-headings': 'No heading styles. Apply Heading 1, 2 or 3 to section titles.',
};

/** What a finding about a nameless object calls it. */
const NAMELESS: Partial<Record<AccessibilityRule, AccessibilityText>> = {
	'missing-alt-text': 'Object',
	'no-header-row': 'Table',
	'complex-table': 'Table',
	'untitled-content-control': 'Empty control',
};

const FIXES: Partial<Record<AccessibilityRule, AccessibilityText>> = {
	'missing-alt-text': 'Add Alt Text',
	'file-name-alt-text': 'Edit Alt Text',
	'no-header-row': 'Turn On Header Row',
	'untitled-content-control': 'Add Title',
	'low-contrast': 'Use Readable Text Color',
};

/** What a finding inside a header, footer, note or text box says about its place. */
function placeName({ location }: AccessibilityIssue): AccessibilityText | undefined {
	const kind = location.story?.split(':')[0];
	if (kind === 'header') return 'Header';
	if (kind === 'footer') return 'Footer';
	if (kind === 'footnote') return 'Footnote';
	if (kind === 'endnote') return 'Endnote';
	return location.kind === 'textBox' ? 'Text box' : undefined;
}

/** Whether the finding's place takes changes: headers, footers and notes can be locked alone. */
const canFix = (core: EditorCore, { location }: AccessibilityIssue) =>
	location.story ? core.host.canEditOutsideBody() : core.canEditBody();

/**
 * The editor of the finding's story. A header, footer or note opens in place on the continuous
 * surface, as a Find match does; where it cannot be edited it is only shown.
 */
function storyView(core: EditorCore, { location }: AccessibilityIssue): EditorView | undefined {
	const { parts, shell } = core;
	const { story: key } = location;
	if (!key) {
		if (parts.activeView()) parts.closeOpenStory(false);
		return core.view;
	}
	if (parts.activeStoryKey() === key) return parts.activeView();
	const story = findStories(core.model).find((item) => findStoryKey(item) === key);
	if (!story) return undefined;
	if (core.pages.viewMode === 'print') core.pages.setViewMode('draft');
	return parts.openFoundStory(story, shell.canvas, shell.paper);
}

/**
 * Shows the finding's place and selects it; undefined when it is gone or cannot be selected. A text
 * box that is edited in place opens for a finding inside it, and is selected otherwise.
 */
function goTo(core: EditorCore, issue: AccessibilityIssue): EditorView | undefined {
	const view = storyView(core, issue);
	const selection = view && accessibilitySelection(view.state.doc, issue);
	if (!view || !selection) return undefined;
	const inside = view.editable && editableBox(selection) ? boxedIssue(issue) : undefined;
	const box = inside && showTextBox(core, selection.from);
	const place = box && accessibilitySelection(box.state.doc, inside!);
	if (box && place) select(core, box, place);
	else select(core, view, selection);
	return place ? box : view;
}

function select(core: EditorCore, view: EditorView, selection: Selection): void {
	if (selection instanceof NodeSelection) {
		if (isArrangeDrawing(selection.node)) selectDrawing(view, selection.from, false);
		else view.dispatch(view.state.tr.setSelection(selection));
		revealDrawing(core, view, selection.from);
	} else view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
}

/** Runs the finding's fix; resolves to the reason it cannot run here, if any. */
async function fix(core: EditorCore, issue: AccessibilityIssue, opener: HTMLElement) {
	if (!canFix(core, issue)) return undefined;
	const inside = boxedIssue(issue);
	if (inside?.location.kind === 'table') {
		const view = storyView(core, issue);
		const reason = view && turnOnBoxHeaderRow(core, view, issue);
		return reason && translate(core.locale, reason);
	}
	const view = goTo(core, issue);
	// A box that did not open: the fix is for what is in it, not for the box.
	if (!view || (inside && view === core.view)) return undefined;
	const { location } = inside ?? issue;
	if (location.kind === 'drawing') runArrange(core, view, { key: 'alt', value: '' });
	else if (location.kind === 'control') core.formatDialogs.open('contentControl', opener);
	else if (location.kind === 'text') {
		if (!view.state.selection.empty)
			applyFontFormat(view, { color: readableTextColor(location.background) });
	} else if (location.kind === 'table') {
		const reason = tableTabReason(core, 'look', tableTabContext(view.state));
		if (reason) return translate(core.locale, reason);
		const { selection } = view.state;
		const [{ runTableTabAction }, tools] = await Promise.all([
			import('./table-tab-actions'),
			loadWordTableTools(),
		]);
		if (view === core.targetView() && view.state.selection === selection)
			runTableTabAction(core, { type: 'tableTab', key: 'look', flag: 'firstRow' }, tools, opener);
	}
	return undefined;
}

/**
 * The fix the pane offers: none inside a text box that is not edited in place, none for a table of a
 * header, footer or note and none for an object that takes no alternative text.
 */
function fixLabel(core: EditorCore, issue: AccessibilityIssue): AccessibilityText | undefined {
	const { location } = issue;
	if (location.kind === 'textBox') return takesBoxFix(core, issue) ? FIXES[issue.rule] : undefined;
	// The Table Design options work on the body's tables only.
	if (location.kind === 'table' && location.story) return undefined;
	if (location.kind === 'drawing' && !location.story && core.view) {
		const { state } = core.view;
		const selection = accessibilitySelection(state.doc, issue);
		if (!selection || !describedDrawing(selection)) return undefined;
	}
	return FIXES[issue.rule];
}

/** The pause in typing a scan waits for, in milliseconds: ten times what the last scan took. */
const MIN_PAUSE = 400;
const MAX_PAUSE = 10_000;

const panes = new WeakMap<EditorCore, (opener?: HTMLElement) => void>();

export function toggleAccessibilityPane(core: EditorCore, trigger?: HTMLElement): void {
	const known = panes.get(core);
	if (known) return known(trigger);
	const dock = core.shell.canvas?.parentElement;
	if (!dock) return;
	const doc = dock.ownerDocument;
	let opener = trigger;
	const { element, heading, close, list, hide } = selectionPaneFrame(doc, () => {
		if (opener?.isConnected) opener.focus({ preventScroll: true });
		else if (core.view) focusView(core.view);
	});
	element.className = 'dve-selection-pane dve-accessibility-pane';
	// Keep native button behavior while isolating the pane from editor shortcuts.
	for (const type of ['keydown', 'keypress', 'keyup'])
		element.addEventListener(type, (event) => event.stopPropagation());
	const style = doc.createElement('style');
	style.textContent = css;
	element.prepend(style);
	const intro = doc.createElement('p');
	intro.setAttribute('role', 'status');
	const scope = doc.createElement('p');
	const results = doc.createElement('div');
	list.replaceWith(intro, results, scope);
	dock.append(element);

	let scanned: unknown;
	let scannedModel: unknown;
	/** How long the last scan took, which spaces the next ones out. */
	let spent = 0;
	let signature = '';
	let refusal = '';
	let pending: ReturnType<typeof setTimeout> | undefined;
	let report: Awaited<ReturnType<typeof checkDocumentAccessibility>> | undefined;

	function item(issue: AccessibilityIssue, index: number): HTMLElement {
		const { locale } = core;
		const row = doc.createElement('li');
		const nameless = NAMELESS[issue.rule];
		const place = placeName(issue);
		const message = accessibilityText(locale, MESSAGES[issue.rule], {
			name: issue.subject || (nameless ? accessibilityText(locale, nameless) : ''),
		});
		const words = place ? `${message} (${accessibilityText(locale, place)})` : message;
		if (issue.location.kind === 'document') {
			const note = doc.createElement('p');
			note.textContent = words;
			row.append(note);
			return row;
		}
		const go = doc.createElement('button');
		go.type = 'button';
		go.dataset.issue = String(index);
		go.dataset.rule = issue.rule;
		go.textContent = words;
		go.title = words;
		go.addEventListener('click', () => goTo(core, issue));
		row.append(go);
		const label = fixLabel(core, issue);
		if (label) {
			const apply = doc.createElement('button');
			apply.type = 'button';
			apply.className = 'dve-accessibility-fix';
			apply.dataset.fix = String(index);
			apply.textContent = accessibilityText(locale, label);
			apply.setAttribute('aria-label', `${apply.textContent}: ${words}`);
			apply.disabled = !canFix(core, issue);
			apply.addEventListener('click', () => {
				fix(core, issue, apply)
					.then((reason) => {
						refusal = reason ?? '';
						render();
					})
					.catch((error: unknown) => core.host.reportError(error));
			});
			row.append(apply);
		}
		return row;
	}

	function render(): void {
		if (element.hidden || !report) return;
		const { locale } = core;
		const next = JSON.stringify([
			locale,
			report,
			refusal,
			core.canEditBody(),
			core.host.canEditOutsideBody(),
		]);
		if (next === signature) return;
		signature = next;
		const title = translate(locale, 'Accessibility');
		heading.textContent = title;
		element.setAttribute('aria-label', title);
		close.setAttribute('aria-label', translate(locale, 'Close'));
		const { issues, truncated } = report;
		intro.textContent =
			refusal ||
			accessibilityText(
				locale,
				issues.length ? 'Inspection Results' : 'No accessibility issues found.',
			);
		scope.textContent = accessibilityText(
			locale,
			'Comments are not checked. Text over a picture, a gradient or a shape without its own fill is not checked for contrast.',
		);
		const active = core.element.shadowRoot?.activeElement;
		const focused = active instanceof HTMLElement && results.contains(active) ? active.dataset : {};
		const { issue: wasIssue, fix: wasFix } = focused;
		const sections: HTMLElement[] = [];
		for (const [severity, name] of SECTIONS) {
			const rows = issues.flatMap((issue, index) =>
				issue.severity === severity ? [item(issue, index)] : [],
			);
			if (!rows.length) continue;
			const section = doc.createElement('section');
			section.dataset.severity = severity;
			const caption = doc.createElement('h3');
			caption.textContent = accessibilityText(locale, name, { count: rows.length });
			const entries = doc.createElement('ul');
			entries.append(...rows);
			section.append(caption, entries);
			sections.push(section);
		}
		if (truncated) {
			const note = doc.createElement('p');
			note.textContent = accessibilityText(
				locale,
				'Some results are not listed. Fix the ones shown, then the pane checks again.',
			);
			sections.push(note);
		}
		results.replaceChildren(...sections);
		if (wasIssue === undefined && wasFix === undefined) return;
		// The fixed finding is gone: the one now in its place takes the focus, else Close.
		const again =
			results.querySelector<HTMLElement>(
				wasFix === undefined ? `[data-issue="${wasIssue}"]` : `[data-fix="${wasFix}"]`,
			) ?? results.querySelector<HTMLElement>('button');
		(again ?? close).focus();
	}

	async function scan(): Promise<void> {
		pending = undefined;
		if (element.hidden || !element.isConnected) return;
		const { view } = core;
		if (!view) return;
		const { doc: live } = view.state;
		if (live !== scanned || core.model !== scannedModel) {
			const started = performance.now();
			const model = currentModel(core);
			const next = await checkDocumentAccessibility(model);
			// The first scan's time includes loading the rules; the next one corrects it.
			spent = performance.now() - started;
			if (core.view !== view || view.state.doc !== live || core.model !== model) return schedule();
			scanned = live;
			scannedModel = model;
			report = next;
		}
		render();
	}
	const run = () => void scan().catch((error: unknown) => core.host.reportError(error));
	/** Checks again once typing pauses, for longer in a document that takes long to check. */
	function schedule(): void {
		clearTimeout(pending);
		pending = setTimeout(run, Math.min(MAX_PAUSE, Math.max(MIN_PAUSE, spent * 10)));
	}
	core.element.addEventListener('editor-state-change', () => {
		if (element.hidden || !element.isConnected) return;
		if (core.view?.state.doc === scanned && core.model === scannedModel) return render();
		refusal = '';
		schedule();
	});
	const toggle = (next?: HTMLElement) => {
		if (!element.hidden) return hide();
		opener = next;
		element.hidden = false;
		scanned = undefined;
		signature = '';
		run();
		close.focus();
	};
	panes.set(core, toggle);
	toggle(trigger);
}
