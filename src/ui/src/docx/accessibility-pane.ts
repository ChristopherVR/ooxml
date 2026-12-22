// Review > Check Accessibility: the Accessibility pane. It lists the document's findings in Word's
// three sections (errors, warnings, tips), goes to each and offers the fix where the editor has
// one. The scan is the core's `checkDocumentAccessibility`; this file words and wires it.
import { NodeSelection } from 'prosemirror-state';
import { readableTextColor } from 'ooxml-core/color';
import {
	checkDocumentAccessibility,
	type AccessibilityIssue,
	type AccessibilityRule,
	type AccessibilitySeverity,
} from 'ooxml-core/docx';
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { selectionPaneFrame } from '../chrome/selection-pane';
import { accessibilitySelection } from './accessibility-targets';
import { runArrange } from './arrange-controller';
import { revealDrawing } from './arrange-pane';
import { drawingPositions, isArrangeDrawing, selectDrawing } from './arrange-selection';
import { currentModel } from './current-model';
import type { EditorCore } from './editor-core';
import { focusView } from './focus-view';
import { applyFontFormat } from './font-format';
import { accessibilityText, type AccessibilityText } from './locales/accessibility';
import { translate } from './localization';
import css from './styles/accessibility-pane.css?raw';
import { tableTabContext, tableTabReason } from './table-tab-context';

const SECTIONS: readonly [AccessibilitySeverity, AccessibilityText][] = [
	['error', 'Errors ({count})'],
	['warning', 'Warnings ({count})'],
	['tip', 'Tips ({count})'],
];

const MESSAGES: Readonly<Record<AccessibilityRule, AccessibilityText>> = {
	'missing-alt-text': 'Missing alt text: {name}',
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
	'no-header-row': 'Turn On Header Row',
	'untitled-content-control': 'Add Title',
	'low-contrast': 'Use Readable Text Color',
};

/** Shows the finding's place in the body and selects it; false when it is gone. */
function goTo(core: EditorCore, issue: AccessibilityIssue): boolean {
	if (core.parts.activeView()) core.parts.closeOpenStory(false);
	const { view } = core;
	const selection = view && accessibilitySelection(view.state.doc, issue);
	if (!view || !selection) return false;
	if (selection instanceof NodeSelection) {
		if (isArrangeDrawing(selection.node)) selectDrawing(view, selection.from, false);
		else view.dispatch(view.state.tr.setSelection(selection));
		revealDrawing(core, view, selection.from);
	} else view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
	return true;
}

/** Runs the finding's fix; resolves to the reason it cannot run here, if any. */
async function fix(core: EditorCore, issue: AccessibilityIssue, opener: HTMLElement) {
	if (!goTo(core, issue)) return undefined;
	const { view } = core;
	const { location } = issue;
	if (!view || !core.canEditBody()) return undefined;
	if (location.kind === 'drawing') {
		// The Alt Text dialog works on the drawings the Arrange commands do.
		if (drawingPositions(view.state).length) runArrange(core, view, { key: 'alt', value: '' });
	} else if (location.kind === 'control') core.formatDialogs.open('contentControl', opener);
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
		if (view === core.view && view.state.selection === selection)
			runTableTabAction(core, { type: 'tableTab', key: 'look', flag: 'firstRow' }, tools, opener);
	}
	return undefined;
}

/** Whether the pane offers the fix: charts and SmartArt take alt text nowhere in the editor yet. */
function fixLabel(core: EditorCore, issue: AccessibilityIssue): AccessibilityText | undefined {
	if (issue.rule === 'missing-alt-text') {
		const selection = core.view && accessibilitySelection(core.view.state.doc, issue);
		if (!(selection instanceof NodeSelection) || !isArrangeDrawing(selection.node))
			return undefined;
		const { vmlFloat, vmlPicture } = selection.node.attrs;
		if (vmlFloat && !vmlPicture) return undefined;
	}
	return FIXES[issue.rule];
}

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
	let signature = '';
	let refusal = '';
	let pending: ReturnType<typeof setTimeout> | undefined;
	let report: Awaited<ReturnType<typeof checkDocumentAccessibility>> | undefined;

	function item(issue: AccessibilityIssue, index: number): HTMLElement {
		const { locale } = core;
		const row = doc.createElement('li');
		const nameless = NAMELESS[issue.rule];
		const words = accessibilityText(locale, MESSAGES[issue.rule], {
			name: issue.subject || (nameless ? accessibilityText(locale, nameless) : ''),
		});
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
			apply.disabled = !core.canEditBody();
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
		const next = JSON.stringify([locale, report, refusal, core.canEditBody()]);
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
				issues.length
					? 'Inspection Results'
					: 'No accessibility issues found in the document body.',
			);
		scope.textContent = accessibilityText(
			locale,
			'Headers, footers, notes and text boxes are not checked.',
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
		if (live !== scanned) {
			const next = await checkDocumentAccessibility(currentModel(core));
			if (core.view !== view || view.state.doc !== live) return schedule();
			scanned = live;
			report = next;
		}
		render();
	}
	const run = () => void scan().catch((error: unknown) => core.host.reportError(error));
	function schedule(): void {
		clearTimeout(pending);
		pending = setTimeout(run, 400);
	}
	core.element.addEventListener('editor-state-change', () => {
		if (element.hidden || !element.isConnected) return;
		if (core.view?.state.doc !== scanned) refusal = '';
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
