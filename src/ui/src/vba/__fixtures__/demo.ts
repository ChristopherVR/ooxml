/**
 * The VBA elements on one page, for the browser check (`scripts/vba-browser-check.mjs`) and for
 * looking at them by hand: the trust bar, the docked editor and buttons that open the Macros
 * dialog, a MsgBox and an InputBox. `window.vbaDemo` lets the check drive them.
 */
import { installOfficeUiTheme } from '../../theme';
import type { OfficeUiVbaEditor } from '../editor/vba-editor';
import { registerVbaElements, showVbaInputBox, showVbaMsgBox, type VbaInputBoxOptions, type VbaMsgBoxOptions } from '../index';
import type { OfficeUiVbaMacrosDialog } from '../macros-dialog';
import type { OfficeUiVbaTrustBar } from '../trust-bar';
import type { VbaEditorProject } from '../types';
import { demoHighlighter, demoMacros, demoProcedures, demoProject, generateModule } from './vba-fixtures';

installOfficeUiTheme();
registerVbaElements();

const scope = document.querySelector<HTMLElement>('#scope')!;
const log = document.querySelector<HTMLElement>('#log')!;
const say = (text: string) => {
	log.textContent = text;
};

const trust = document.createElement('office-ui-vba-trust-bar') as OfficeUiVbaTrustBar;
trust.model = { kind: 'disabled', autoExec: ['Workbook_Open', 'Auto_Open'] };
trust.addEventListener('office-vba-trust-enable', () => say('enable'));
trust.addEventListener('office-vba-trust-dismiss', () => say('dismiss'));

const macros = document.createElement('office-ui-vba-macros-dialog') as OfficeUiVbaMacrosDialog;
macros.model = demoMacros();
for (const type of ['run', 'edit', 'create', 'delete', 'options-change'])
	macros.addEventListener(`office-vba-macro-${type}`, (event) => say(`${type}:${(event as CustomEvent).detail.name}`));

let project: VbaEditorProject = demoProject();
const editor = document.createElement('office-ui-vba-editor') as OfficeUiVbaEditor;
editor.project = project;
editor.highlighter = demoHighlighter;
editor.addEventListener('office-vba-source-change', (event) => {
	const { module, source } = (event as CustomEvent<{ module: string; source: string }>).detail;
	project = {
		...project,
		modules: project.modules.map((item) => (item.id === module ? { ...item, source, procedures: demoProcedures(source) } : item)),
	};
	editor.project = project;
});
editor.addEventListener('office-vba-run', (event) => {
	const { procedure } = (event as CustomEvent<{ procedure: string | null }>).detail;
	editor.appendImmediate(`Ran ${procedure ?? '(none)'}`);
	say(`run:${procedure}`);
});
editor.addEventListener('office-vba-editor-close', () => {
	editor.modal = false;
	say('editor-close');
});

const bar = document.createElement('div');
bar.className = 'demo-bar';
const button = (id: string, label: string, act: () => void) => {
	const node = document.createElement('button');
	node.id = id;
	node.textContent = label;
	node.addEventListener('click', act);
	bar.append(node);
};
button('open-macros', 'Macros...', () => (macros.open = true));
button('open-msgbox', 'MsgBox', () => void showVbaMsgBox(scope, { prompt: 'Save the changes?', title: 'Book1', buttons: 3 + 32 + 256 }).then((v) => say(`msgbox:${v}`)));
button('open-inputbox', 'InputBox', () => void showVbaInputBox(scope, { prompt: 'Your name?', title: 'Book1', defaultValue: 'Ann' }).then((v) => say(`inputbox:${v}`)));
button('open-modal', 'Editor as dialog', () => (editor.modal = true));

const pane = document.createElement('div');
pane.className = 'editor-host';
pane.append(editor);
scope.append(trust, bar, pane, macros);

/** The page's handles for the browser check. */
const demo = {
	editor,
	macros,
	trust,
	showVbaMsgBox: (options: VbaMsgBoxOptions) => showVbaMsgBox(scope, options),
	showVbaInputBox: (options: VbaInputBoxOptions) => showVbaInputBox(scope, options),
	/** Replace Module1 with a generated module of `lines` lines and show it. */
	loadBigModule(lines: number) {
		const source = generateModule(lines, true);
		project = {
			...project,
			modules: project.modules.map((item) => (item.id === 'Module1' ? { ...item, source, procedures: demoProcedures(source), diagnostics: [] } : item)),
		};
		editor.project = project;
		editor.openModule('Module1');
	},
	/** Milliseconds the demo highlighter takes over a whole module of `lines` lines. */
	timeFullHighlight(lines: number) {
		const source = generateModule(lines);
		const began = performance.now();
		const tokens = demoHighlighter(source).length;
		return { ms: performance.now() - began, tokens };
	},
	/** Average milliseconds to highlight a `lines`-line window, over `runs` runs. */
	timeWindowHighlight(lines: number, runs: number) {
		const source = generateModule(5000)
			.split(String.fromCharCode(10))
			.slice(2000, 2000 + lines)
			.join(String.fromCharCode(10));
		const began = performance.now();
		for (let run = 0; run < runs; run++) demoHighlighter(source);
		return (performance.now() - began) / runs;
	},
	theme(mode: 'light' | 'dark') {
		scope.setAttribute('data-office-theme', mode);
	},
};
Object.assign(globalThis, { vbaDemo: demo });
