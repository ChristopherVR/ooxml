import { signal, SimpleChange } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { registerPptxWebControls } from '../../../../../../src/ui/src/pptx/web-components';
import { PresentationSubtitleBarComponent } from './presentation-subtitle-bar.component';
import { SubtitleSettingsControlComponent } from './subtitle-settings-control.component';
import { ViewerOptionsService } from './viewer-options.service';

class Recognition extends EventTarget {
	static made: Recognition[] = [];
	onresult: ((event: unknown) => void) | null = null;
	onerror: ((event: unknown) => void) | null = null;
	onend: (() => void) | null = null;
	start = vi.fn();
	stop = vi.fn();
	constructor() {
		super();
		Recognition.made.push(this);
	}
}
const heard = (transcript: string) => ({ resultIndex: 0, results: [[{ transcript }]] });

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	registerPptxWebControls();
});
afterEach(() => {
	TestBed.resetTestingModule();
	vi.unstubAllGlobals();
});

describe('subtitle settings adapter', () => {
	it('updates the viewer store and gives speech recognition the selected language', () => {
		TestBed.configureTestingModule({
			imports: [SubtitleSettingsControlComponent, PresentationSubtitleBarComponent],
			providers: [ViewerOptionsService, provideTranslateService({ fallbackLang: 'en' })],
		});
		TestBed.overrideComponent(PresentationSubtitleBarComponent, { add: { inputs: ['visible'] } });
		const store = TestBed.inject(ViewerOptionsService).store;
		const fixture = TestBed.createComponent(SubtitleSettingsControlComponent);
		fixture.detectChanges();
		(fixture.nativeElement as HTMLElement)
			.querySelector('pptx-ui-subtitle-settings')!
			.dispatchEvent(
				new CustomEvent('subtitle-settings-change', { detail: { spokenLanguage: 'fr-FR' } }),
			);
		expect(store.getOptions().accessibility.subtitleLanguage).toBe('fr-FR');
		const starts: string[] = [];
		class Recognition extends EventTarget {
			lang = '';
			start() {
				starts.push(this.lang);
			}
			stop() {}
		}
		vi.stubGlobal('SpeechRecognition', Recognition);
		const bar = TestBed.createComponent(PresentationSubtitleBarComponent);
		bar.componentRef.setInput('visible', signal(true));
		bar.detectChanges();
		expect(starts).toContain('fr-FR');
		fixture.destroy();
		bar.destroy();
	});

	it('leaves a session ended after captions are turned off, and after a refusal', () => {
		TestBed.configureTestingModule({
			imports: [PresentationSubtitleBarComponent],
			providers: [ViewerOptionsService, provideTranslateService({ fallbackLang: 'en' })],
		});
		TestBed.overrideComponent(PresentationSubtitleBarComponent, { add: { inputs: ['visible'] } });
		Recognition.made = [];
		vi.stubGlobal('SpeechRecognition', Recognition);
		const visible = signal(true);
		const bar = TestBed.createComponent(PresentationSubtitleBarComponent);
		bar.componentRef.setInput('visible', visible);
		bar.detectChanges();
		const captions: string[] = [];
		bar.componentInstance.caption.subscribe((caption) => captions.push(caption));
		const change = (isOn: boolean) => {
			visible.set(isOn);
			bar.componentInstance.ngOnChanges({ visible: new SimpleChange(!isOn, isOn, false) });
		};
		const [first] = Recognition.made;
		const { onend, onresult } = first!;
		change(false);
		change(true);
		onresult!(heard('Late'));
		onend!();
		expect(captions).toEqual([]);
		expect(first!.start).toHaveBeenCalledOnce();
		const second = Recognition.made[1]!;
		const again = second.onend!;
		second.onerror!({ error: 'not-allowed' });
		again();
		expect(second.start).toHaveBeenCalledOnce();
		bar.detectChanges();
		expect((bar.nativeElement as HTMLElement).textContent).toContain('microphoneFailed');
		bar.destroy();
	});
});
