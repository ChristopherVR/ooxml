// The lifecycle events of <teams-app> beyond `teams-ready`: which client is live, the connection
// status and errors. Framework bindings re-emit them (`onClientChange`, `onStatusChange`,
// `onError`), so a host learns about a failed connection without reading the state itself.
import type { TeamsClient, TeamsState } from 'ooxml-core/teams';

/** `teams-client-change`: a client started (workspace, user or server changed) or stopped. */
export interface TeamsClientChangeDetail {
	client: TeamsClient | null;
}

/** `teams-status-change`: the connection status of the live client. */
export interface TeamsStatusDetail {
	status: TeamsState['status'];
	mode: TeamsState['mode'] | null;
}

/**
 * `teams-error`: `start` when a client could not be created from the settings, `connection` when
 * the live client's connection failed (it keeps retrying; the status says when it is back).
 */
export interface TeamsErrorDetail {
	kind: 'start' | 'connection';
	error: Error;
}

export interface TeamsLifecycleEvents {
	'teams-client-change': TeamsClientChangeDetail;
	'teams-status-change': TeamsStatusDetail;
	'teams-error': TeamsErrorDetail;
}

type Emit = <K extends keyof TeamsLifecycleEvents>(
	name: K,
	detail: TeamsLifecycleEvents[K],
) => void;

/**
 * A state listener that turns client and status changes into lifecycle events. Register it with
 * the controller's `subscribe`; it compares with what it last saw, so repeated calls are cheap.
 */
export function lifecycleListener(
	read: () => { client: TeamsClient | null; state: TeamsState | null },
	emit: Emit,
): () => void {
	let client: TeamsClient | null = null;
	let status: TeamsState['status'] | undefined;
	return () => {
		const now = read();
		if (now.client !== client) {
			client = now.client;
			emit('teams-client-change', { client });
			if (!client && status !== undefined && status !== 'disconnected')
				emit('teams-status-change', { status: 'disconnected', mode: null });
			status = undefined;
		}
		const next = now.state?.status;
		if (!now.state || next === undefined || next === status) return;
		status = next;
		emit('teams-status-change', { status: next, mode: now.state.mode });
		if (next === 'error')
			emit('teams-error', {
				kind: 'connection',
				error: new Error('The connection to the workspace server failed'),
			});
	};
}
