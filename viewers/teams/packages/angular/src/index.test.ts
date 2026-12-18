import '@angular/compiler';
import {
	createComponent,
	provideZonelessChangeDetection,
	reflectComponentType,
	type ApplicationRef,
	type ComponentRef,
} from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { TeamsWorkspaceComponent } from './index';
import { TeamsService } from './service';

const LOCAL = { mode: 'local' as const, iceServers: [] };
let app: ApplicationRef | undefined;

afterEach(() => {
	app?.destroy();
	app = undefined;
	document.body.replaceChildren();
	localStorage.clear();
});

/** A real Angular host: inputs go through `setInput`, as a template binding sets them. */
async function create(
	inputs: Record<string, unknown> = {},
): Promise<ComponentRef<TeamsWorkspaceComponent>> {
	app = await createApplication({ providers: [provideZonelessChangeDetection()] });
	const host = document.createElement('div');
	document.body.append(host);
	const component = createComponent(TeamsWorkspaceComponent, {
		environmentInjector: app.injector,
		hostElement: host,
	});
	for (const [name, value] of Object.entries(inputs)) component.setInput(name, value);
	return component;
}
async function attach(component: ComponentRef<TeamsWorkspaceComponent>): Promise<void> {
	app!.attachView(component.hostView);
	component.changeDetectorRef.detectChanges();
	await app!.whenStable();
	await component.instance.element.updateComplete;
}

describe('Angular <teams-workspace>', () => {
	it('declares every input and output to Angular', () => {
		const mirror = reflectComponentType(TeamsWorkspaceComponent)!;
		expect(mirror.inputs.map((input) => input.propName).sort()).toEqual(
			[
				'className',
				'config',
				'embeds',
				'locale',
				'openers',
				'theme',
				'uploadFile',
				'userId',
				'userName',
				'workspaceId',
			].sort(),
		);
		expect(mirror.outputs.map((output) => output.propName).sort()).toEqual(
			[
				'clientChange',
				'configChange',
				'error',
				'openFile',
				'ready',
				'sessionEnded',
				'signedIn',
				'signedOut',
				'statusChange',
			].sort(),
		);
	});

	it('takes inputs, forwards later changes, emits outputs and keeps a state signal', async () => {
		const component = await create({ workspaceId: 'ng-one', userName: 'Ada', config: LOCAL });
		const workspace = component.instance;
		expect(workspace.client).toBeNull();
		expect(workspace.handle.client).toBeNull();
		expect(() => workspace.element).toThrow('Teams is not mounted');
		const ready = vi.fn();
		const clientChange = vi.fn();
		workspace.ready.subscribe(ready);
		workspace.clientChange.subscribe(clientChange);
		await attach(component);
		expect(component.location.nativeElement.querySelector('teams-app')).toBe(workspace.element);
		expect(workspace.element.workspaceId).toBe('ng-one');
		expect(ready).toHaveBeenCalledOnce();
		expect(clientChange).toHaveBeenCalledWith({ client: workspace.client });
		expect(workspace.state()?.user.name).toBe('Ada');
		// `state` is read-only: no `set` or `update` on the public signal.
		expect('set' in workspace.state).toBe(false);

		// A change after mount reaches the element through the signal input.
		component.setInput('workspaceId', 'ng-two');
		component.setInput('className', 'wide');
		component.changeDetectorRef.detectChanges();
		await app!.whenStable();
		expect(workspace.element.workspaceId).toBe('ng-two');
		expect(workspace.element.classList.contains('wide')).toBe(true);

		component.destroy();
		expect(workspace.client).toBeNull();
		expect(workspace.state()).toBeNull();
	});

	it('TeamsService.follow works before mount and keeps following across remounts', async () => {
		const component = await create({ workspaceId: 'ng-follow', userName: 'Lin', config: LOCAL });
		const workspace = component.instance;
		const service = new TeamsService();
		// Before mount: no throw, nothing to show yet.
		expect(() => service.follow(workspace)).not.toThrow();
		expect(service.state()).toBeNull();
		expect('set' in service.state).toBe(false);
		await attach(component);
		expect(service.state()?.user.name).toBe('Lin');
		expect(service.client()).toBe(workspace.client);

		// Remount the binding (as a host re-creating its view would): the service follows the new
		// element, not the destroyed one.
		const first = workspace.element;
		workspace.ngAfterViewInit();
		await workspace.element.updateComplete;
		expect(workspace.element).not.toBe(first);
		expect(service.state()?.user.name).toBe('Lin');
		expect(service.client()).toBe(workspace.client);
		workspace.disconnect();
		await workspace.element.updateComplete;
		expect(service.state()).toBeNull();
		service.ngOnDestroy();
		component.destroy();
	});
});
