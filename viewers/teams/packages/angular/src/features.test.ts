import '@angular/compiler';
import {
	Component,
	ViewChild,
	createComponent,
	provideZonelessChangeDetection,
	signal,
	viewChild,
} from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import {
	describeTeamsFeatures,
	type PageState,
} from '../../web-component/src/test-support/features';
import {
	TeamsWorkspaceComponent,
	injectTeamsAssistant,
	injectTeamsCollaboration,
	provideOfficeDefaults,
} from './index';

describeTeamsFeatures('Angular', async (host, initial) => {
	const state = signal<PageState>(initial);
	@Component({
		selector: 'teams-feature-page',
		standalone: true,
		imports: [TeamsWorkspaceComponent],
		template: `@if (page().show) {
			<teams-workspace
				[workspaceId]="page().props.workspaceId"
				[userName]="page().props.userName"
				[userId]="page().props.userId"
				[config]="page().props.config"
				[theme]="page().props.theme"
				[locale]="page().props.locale"
			/>
		}`,
	})
	class Page {
		readonly page = state;
		// The decorator is the metadata ngtsc would add to a signal query.
		@ViewChild(TeamsWorkspaceComponent, { isSignal: true } as never)
		readonly workspace = viewChild(TeamsWorkspaceComponent);
		readonly presence = injectTeamsCollaboration(this.workspace);
		readonly assistant = injectTeamsAssistant(this.workspace, () => state().assistant);
	}
	const app = await createApplication({
		providers: [
			provideZonelessChangeDetection(),
			...(initial.defaults ? [provideOfficeDefaults(() => state().defaults ?? {})] : []),
		],
	});
	const page = createComponent(Page, { environmentInjector: app.injector, hostElement: host });
	app.attachView(page.hostView);
	return {
		set: (patch) => state.update((current) => ({ ...current, ...patch })),
		presence: () => page.instance.presence(),
		assistant: () => ({ ...page.instance.assistant, state: page.instance.assistant.state() }),
		unmount: () => app.destroy(),
	};
});
