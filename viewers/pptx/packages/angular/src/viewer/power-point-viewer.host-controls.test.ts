import { ViewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
/** The host's own drawing toolbar and assistant, through the real `PowerPointViewerComponent`. */
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll } from 'vitest';

import { describeHostControls } from '../../../shared/test-utils/host-controls-contract.mjs';
import { resolveViewerComponentResources } from './component-resources.test-support';
import { PowerPointViewerComponent } from './power-point-viewer.component';
import { declareSignalFields } from './signal-inputs.test-support';

beforeAll(async () => {
	declareSignalFields(PowerPointViewerComponent, import.meta.dirname);
	// The compiler finds this query in the source; plain JIT has to be told, as for the inputs.
	ViewChild('viewerRoot', { isSignal: true } as { static?: boolean })(
		PowerPointViewerComponent.prototype,
		'viewerRoot',
	);
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

let fixture: ComponentFixture<PowerPointViewerComponent> | undefined;

afterEach(() => {
	fixture = undefined;
	TestBed.resetTestingModule();
});

describeHostControls({
	Handler: PptxHandler,
	async settle() {
		fixture?.detectChanges();
		await fixture?.whenStable();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
		fixture?.detectChanges();
	},
	mount({ content, canEdit, onActiveToolChange }) {
		TestBed.configureTestingModule({ providers: [provideTranslateService()] });
		const created = TestBed.createComponent(PowerPointViewerComponent);
		fixture = created;
		const root = created.nativeElement as HTMLElement;
		document.body.append(root);
		created.componentInstance.activeToolChange.subscribe(onActiveToolChange);
		const inputs = { googleFonts: false, autosaveInput: false, canEditInput: canEdit, content };
		for (const [name, value] of Object.entries(inputs)) created.componentRef.setInput(name, value);
		return {
			api: () => created.componentInstance,
			root,
			unmount() {
				created.destroy();
				root.remove();
			},
		};
	},
});
