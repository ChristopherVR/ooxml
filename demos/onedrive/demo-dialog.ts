/** Demo-only: what the two OneDrive dialogs of the demos share, their frame, palette and life. */
import { html, type TemplateResult } from 'lit';
import { OfficeElement, controlStyles, defineOfficeCloudDialog } from 'ooxml-ui/controls';

import css from './demo-dialog.css?raw';

/** Whether the page shows a dark theme: the demo toggle, an editor's theme, else the system. */
function prefersDark(): boolean {
	const root = document.documentElement;
	const explicit = root.dataset.theme ?? root.getAttribute('data-office-theme');
	if (explicit === 'dark') return true;
	if (explicit === 'light') return false;
	if (document.querySelector('[data-office-theme="dark"], [theme="dark"], .dark')) return true;
	if (document.querySelector('[data-office-theme="light"], [theme="light"]')) return false;
	return matchMedia('(prefers-color-scheme: dark)').matches;
}

/** A dialog that is open while it is in the page and answers with `result` once it has closed. */
export abstract class DemoDialog<Result> extends OfficeElement {
	static override styles = controlStyles(css);
	protected result: Result | undefined;

	/** Resolves undefined when the user closes it, or when it is already open (a second click). */
	async ask(): Promise<Result | undefined> {
		await defineOfficeCloudDialog();
		if (document.querySelector(this.localName)) return undefined;
		this.classList.toggle('dark-page', prefersDark());
		return new Promise((resolve) => {
			this.addEventListener('office-dialog-closed', () => {
				this.remove();
				resolve(this.result);
			});
			document.body.append(this);
		});
	}

	protected finish(result: Result | undefined): void {
		this.result = result;
		this.renderRoot.querySelector<HTMLElement & { close(): void }>('.frame')!.close();
	}

	protected frame(heading: string, content: TemplateResult, size?: 'large'): TemplateResult {
		return html`<office-ui-cloud-dialog class="frame" open heading=${heading} .size=${size ?? null}
			>${content}</office-ui-cloud-dialog
		>`;
	}
}
