/**
 * Demo-only: "Open from OneDrive" for a demo's start page, where File > Open is not reachable yet
 * because no document is open. It shows the shared `<office-ui-cloud-files>` browser with the
 * demo's own provider in the shared storage dialog. A real host builds this from its own UI and
 * calls the editor's `openCloudFile(file)` with what the user picked.
 */
import { html } from 'lit';
import type { CloudFileKind, CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
import { defineCloudFiles, definer } from 'ooxml-ui/controls';

import { DemoDialog } from './demo-dialog';

class DemoCloudPicker extends DemoDialog<CloudOpenedFile> {
	provider!: CloudFileProvider;
	accept!: readonly CloudFileKind[];
	heading!: string;

	protected override render() {
		return this.frame(
			this.heading,
			html`<office-ui-cloud-files
				.providers=${[this.provider]}
				.accept=${this.accept}
				@office-cloud-file-open=${(event: CustomEvent<{ file: CloudOpenedFile }>) =>
					this.finish(event.detail.file)}
			></office-ui-cloud-files>`,
			'large',
		);
	}
}

const define = definer('ooxml-demo-cloud-picker', () => DemoCloudPicker, [defineCloudFiles]);

/** Resolves with the file the user opened, or undefined when the dialog was closed. */
export function pickCloudFile(
	provider: CloudFileProvider,
	accept: readonly CloudFileKind[],
	title = 'Open from OneDrive',
): Promise<CloudOpenedFile | undefined> {
	define();
	return Object.assign(new DemoCloudPicker(), { provider, accept, heading: title }).ask();
}
