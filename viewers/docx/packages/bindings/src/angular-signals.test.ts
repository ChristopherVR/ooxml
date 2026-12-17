// @vitest-environment jsdom
// `WordEditorSignalsComponent` through a real Angular template: signal inputs, `[(readOnly)]`,
// outputs, `ready`, the handle and the read-only state signal, and `setInput` from code.
import '@angular/compiler';
import {
	Component,
	createComponent,
	isSignal,
	provideZonelessChangeDetection,
	reflectComponentType,
	signal,
	ViewChild,
	type ApplicationRef,
} from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { angularOutputName, optionNames } from 'ooxml-ui/bindings';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument } from '../../core/src/index';
import { EDITOR_CONTRACT, EDITOR_PROP_KEYS, type EditorHandle } from './index';
import { WordEditorComponent, WordEditorSignalsComponent } from './angular';

afterEach(() => document.body.replaceChildren());
const sorted = (values: Iterable<string>) => [...values].sort();
const editor = () => document.querySelector('docx-editor')!;

@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: `<word-editor-signals
		[locale]="locale()"
		[(readOnly)]="readOnly"
		(zoomChange)="zooms.push($event)"
		(documentLoad)="loads.push($event)"
		(ready)="readies.push($event)"
	/>`,
})
class Host {
	readonly locale = signal('de');
	readOnly = false;
	readonly zooms: number[] = [];
	readonly loads: unknown[] = [];
	readonly readies: EditorHandle[] = [];
	// A decorator query: a JIT-compiled test host has no compiler to see a `viewChild()` signal.
	@ViewChild(WordEditorSignalsComponent) component!: WordEditorSignalsComponent;
}

async function render<T>(type: new () => T) {
	const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const hostElement = document.body.appendChild(document.createElement('div'));
	const ref = createComponent(type, { environmentInjector: app.injector, hostElement });
	app.attachView(ref.hostView);
	ref.changeDetectorRef.detectChanges();
	return { app, ref };
}
const settle = async (app: ApplicationRef) => {
	await app.whenStable();
	await Promise.resolve();
};

describe('WordEditorSignalsComponent', () => {
	it('declares one signal input per prop and one output per event, as the decorators do', () => {
		const mirror = reflectComponentType(WordEditorSignalsComponent)!;
		expect(sorted(mirror.inputs.map((input) => input.propName))).toEqual(sorted(EDITOR_PROP_KEYS));
		expect(mirror.inputs.every((input) => input.isSignal)).toBe(true);
		const outputs = optionNames(EDITOR_CONTRACT)
			.filter((option) => option !== 'onLoad')
			.map(angularOutputName);
		expect(sorted(mirror.outputs.map((output) => output.templateName))).toEqual(sorted(outputs));
		const classic = reflectComponentType(WordEditorComponent)!;
		expect(sorted(mirror.outputs.map((output) => output.templateName))).toEqual(
			sorted(classic.outputs.map((output) => output.templateName)),
		);
	});

	it('binds inputs, [(readOnly)] and outputs through a template', async () => {
		const { app, ref } = await render(Host);
		try {
			const host = ref.instance;
			const component = host.component;
			expect(host.readies).toEqual([component.handle]);
			expect(editor().locale).toBe('de');
			host.locale.set('fr');
			await settle(app);
			expect(editor().locale).toBe('fr');
			// The editor's own switch flows back into the host's field through `[(readOnly)]`.
			component.handle.setMode('view');
			await settle(app);
			expect(host.readOnly).toBe(true);
			expect(component.readOnly()).toBe(true);
			expect(component.handle.setZoom(150)).toBe(true);
			expect(host.zooms).toEqual([150]);
			expect(component.state()?.zoom).toBe(150);
			editor().documentModel = createDocument();
			await vi.waitFor(() => expect(host.loads).toHaveLength(1));
		} finally {
			// A non-English locale lazy-loads the Insert ribbon strings; let that import finish before
			// teardown, or Vitest reports it as an unhandled rejection.
			await vi.dynamicImportSettled();
			ref.destroy();
			app.destroy();
		}
	});

	it('takes setInput and output subscriptions from code; the state is read-only', async () => {
		const { app, ref } = await render(WordEditorSignalsComponent);
		const component = ref.instance;
		const zoom = vi.fn();
		const subscription = component.zoomChange.subscribe(zoom);
		try {
			expect(isSignal(component.state)).toBe(true);
			expect('set' in component.state).toBe(false);
			expect(component.state()?.zoom).toBe(100);
			ref.setInput('locale', 'fr');
			ref.setInput('readOnly', true);
			ref.changeDetectorRef.detectChanges();
			await settle(app);
			expect(editor().locale).toBe('fr');
			expect(editor().readOnly).toBe(true);
			component.handle.setZoom(80);
			expect(zoom).toHaveBeenLastCalledWith(80);
			subscription.unsubscribe();
			component.handle.setZoom(90);
			expect(zoom).toHaveBeenCalledTimes(1);
		} finally {
			// A non-English locale lazy-loads the Insert ribbon strings; let that import finish before
			// teardown, or Vitest reports it as an unhandled rejection.
			await vi.dynamicImportSettled();
			ref.destroy();
			app.destroy();
		}
		expect(component.state()).toBeNull();
		expect(() => component.handle.setZoom(100)).toThrow();
	});
});
