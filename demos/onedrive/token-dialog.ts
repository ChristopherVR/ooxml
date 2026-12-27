/**
 * Demo-only: shown when a demo has no app registration configured. It asks for one and, for a quick
 * personal test, accepts an access token pasted from Microsoft Graph Explorer. Products never show
 * this; their File > Open only calls the provider's `signIn`.
 */
import { html } from 'lit';
import { definer } from 'ooxml-ui/controls';

import { DemoDialog } from './demo-dialog';

export type DemoSignInChoice =
	| { readonly kind: 'token'; readonly token: string; readonly clientId: string }
	| { readonly kind: 'clientId'; readonly clientId: string; readonly authority: string };

class DemoSignInDialog extends DemoDialog<DemoSignInChoice> {
	static override properties = { error: { state: true } };
	declare error: string;
	clientId = '';
	authority = 'consumers';

	constructor() {
		super();
		this.error = '';
	}

	private submit(event: SubmitEvent): void {
		event.preventDefault();
		const data = new FormData(event.currentTarget as HTMLFormElement);
		const value = (name: string) => String(data.get(name) ?? '').trim();
		const token = value('token').replace(/^Bearer\s+/iu, '');
		const clientId = value('clientId');
		if (token) {
			this.finish({ kind: 'token', token, clientId });
		} else if (clientId) {
			this.finish({ kind: 'clientId', clientId, authority: value('authority') });
		} else {
			this.error = 'Enter a client ID or paste an access token.';
			this.renderRoot.querySelector('input')?.focus();
		}
	}

	protected override render() {
		return this.frame(
			'Connect OneDrive (demo)',
			html`<form id="connect" @submit=${this.submit}>
					<p class="lead">
						This demo has no Microsoft sign-in of its own. Use your app registration; your own
						application brings its own sign-in.
					</p>
					<p class="error" role="alert">${this.error}</p>
					<label
						>Application (client) ID<input
							name="clientId"
							autocomplete="off"
							spellcheck="false"
							placeholder="00000000-0000-0000-0000-000000000000"
							aria-describedby="remembered"
							.defaultValue=${this.clientId}
					/></label>
					<small id="remembered"
						>Remembered in this browser after a successful sign-in. Clear it to forget it.</small
					>
					<label
						>Accounts<select name="authority">
							<option value="consumers">Personal Microsoft accounts</option>
							<option value="common" ?selected=${this.authority === 'common'}>
								Work, school or personal
							</option>
						</select></label
					>
					<details>
						<summary>Quick personal test with an access token</summary>
						<label
							>Access token<input
								name="token"
								type="password"
								autocomplete="off"
								spellcheck="false"
								aria-describedby="memory"
							/><small id="memory"
								>Copy one from Microsoft Graph Explorer. It is kept in memory until you close or
								reload this page, and is used instead of the client ID.</small
							></label
						>
					</details>
				</form>
				<button slot="footer" type="button" @click=${() => this.finish(undefined)}>Cancel</button>
				<button slot="footer" class="primary" form="connect">Continue</button>`,
		);
	}
}

const define = definer('ooxml-demo-onedrive-sign-in', () => DemoSignInDialog);

/** Ask how to sign in; resolves undefined when cancelled. `error` explains a previous failure. */
export function askDemoSignIn(defaults: { clientId: string; authority: string; error?: string }) {
	define();
	return Object.assign(new DemoSignInDialog(), defaults).ask();
}
