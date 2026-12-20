// The Angular hosts (see `feature-host.ts`), one per editor component.
import {
	Component,
	createComponent,
	provideZonelessChangeDetection,
	signal,
	viewChild,
	ViewChild,
	type Type,
} from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import {
	injectOfficeDefaults,
	injectWordAssistant,
	injectWordCollaboration,
	provideOfficeDefaults,
	WordEditorComponent,
	WordEditorSignalsComponent,
} from '../angular';
import type { HostProps, MountHost } from './feature-host';

/** The props of the host under test: the provider and the template read them as signals. */
const props = signal<HostProps>({ show: false });
// The metadata the compiler adds to a `viewChild()` field, which a JIT-compiled test lacks.
const signalQuery = { isSignal: true } as object;

const template = (selector: string) => `@if (props().show) {
	<${selector}
		[theme]="props().theme"
		[locale]="props().locale"
		[clockDefaults]="props().clockDefaults"
		[documentModel]="props().documentModel"
		[collaboration]="props().collaboration"
	/>
}`;

class HostBase {
	readonly props = props;
	readonly defaults = injectOfficeDefaults();
}
@Component({
	standalone: true,
	imports: [WordEditorComponent],
	template: template('word-editor'),
})
class Host extends HostBase {
	@ViewChild(WordEditorComponent, signalQuery)
	readonly editor = viewChild(WordEditorComponent);
	readonly sharing = injectWordCollaboration(this.editor);
	readonly tools = injectWordAssistant(this.editor, () => props().assistant ?? {});
}
@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: template('word-editor-signals'),
})
class SignalsHost extends HostBase {
	@ViewChild(WordEditorSignalsComponent, signalQuery)
	readonly editor = viewChild(WordEditorSignalsComponent);
	readonly sharing = injectWordCollaboration(this.editor);
	readonly tools = injectWordAssistant(this.editor, () => props().assistant ?? {});
}

const angularHost =
	(type: Type<Host | SignalsHost>): MountHost =>
	async (hostElement, initial) => {
		props.set(initial);
		const app = await createApplication({
			providers: [
				provideZonelessChangeDetection(),
				...(initial.defaults ? [provideOfficeDefaults(() => props().defaults ?? {})] : []),
			],
		});
		const component = createComponent(type, { environmentInjector: app.injector, hostElement });
		app.attachView(component.hostView);
		await app.whenStable();
		const { sharing, tools, defaults } = component.instance;
		return {
			collaboration: sharing.state,
			sharing,
			assistant: tools.state,
			tools,
			defaults,
			async set(patch) {
				props.update((current) => ({ ...current, ...patch }));
				await app.whenStable();
			},
			destroy() {
				component.destroy();
				app.destroy();
			},
		};
	};
export const angularDecorators = angularHost(Host);
export const angularSignals = angularHost(SignalsHost);
