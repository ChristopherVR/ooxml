import { Injectable, type OnDestroy, signal } from '@angular/core';
import {
	createTeams,
	type TeamsClient,
	type TeamsClientOptions,
	type TeamsState,
	type TeamsStateSource,
} from 'teams-viewer';

/**
 * The raw service: provide it in a component (`providers: [TeamsService]`), call `connect()`
 * once and read `state()` (an Angular signal) in templates. Actions are on `client()`.
 *
 *   svc.connect({ workspaceId: 'acme', user, config });
 *   svc.state()?.channels;   svc.client()?.send({ text: 'hi' });
 */
@Injectable()
export class TeamsService implements OnDestroy {
	readonly client = signal<TeamsClient | null>(null);
	readonly state = signal<TeamsState | null>(null);
	private off: (() => void) | null = null;
	private owned = true;

	connect(options: TeamsClientOptions): TeamsClient {
		this.disconnect();
		const created = createTeams(options);
		this.client.set(created);
		this.state.set(created.getState());
		this.off = created.subscribe(() => this.state.set(created.getState()));
		return created;
	}

	/**
	 * Follow a source this service does not own instead: a mounted `<teams-workspace>` (the
	 * component is its handle) or a client created elsewhere. `state()` then follows the workspace
	 * on screen, across its client restarts; `disconnect()` stops following without destroying it.
	 */
	follow(source: TeamsStateSource & { readonly client?: TeamsClient | null }): void {
		this.disconnect();
		const read = (): void => {
			this.state.set(source.getState() ?? null);
			this.client.set('client' in source ? (source.client ?? null) : (source as TeamsClient));
		};
		this.owned = false;
		this.off = source.subscribe(read);
		read();
	}

	disconnect(): void {
		this.off?.();
		this.off = null;
		if (this.owned) this.client()?.destroy();
		this.owned = true;
		this.client.set(null);
		this.state.set(null);
	}

	ngOnDestroy(): void {
		this.disconnect();
	}
}
