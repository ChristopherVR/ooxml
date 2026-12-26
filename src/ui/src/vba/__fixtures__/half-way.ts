// Test-only: a document whose macro has written its first half and waits in a message box.
import { setVbaProjectInPackage } from 'ooxml-core/opc/vba';
import { createVbaProjectModel, type VbaHostProduct } from 'ooxml-core/vba';
import { expect, vi } from 'vitest';
import { VBA_MACROS_EVENTS, VBA_TRUST_EVENTS } from '../index';
import { requestVbaCommand } from '../commands';
import * as sandbox from '../host/index';
import type { OfficeUiVbaMacrosDialog } from '../macros-dialog';
// Loaded before the first test, which would else wait for its transform.
import '../session';
import { testVbaWorker } from './worker';

/** The worker and the dialogs load on first use. */
const SLOW = { timeout: 10_000 };

/** `bytes` with the macro `Mark`: `first`, a message box, then `second`. */
export async function withTwoSteps(
	host: VbaHostProduct,
	bytes: Uint8Array,
	first: string,
	second: string,
): Promise<Uint8Array> {
	const project = createVbaProjectModel(host);
	const module = project.addModule('standard');
	project.setModuleCode(
		module.name,
		`Public Sub Mark()\n ${first}\n MsgBox "Wait"\n ${second}\nEnd Sub`,
	);
	return (await setVbaProjectInPackage(bytes, project.toBytes())).bytes;
}

/** Macros run in this process; the caller restores all mocks. */
export const useTestSandbox = () =>
	vi.spyOn(sandbox, 'createVbaSandboxChannel').mockImplementation(async () => testVbaWorker());

/**
 * What a test does with the macro of `host`; its trust bar and dialogs are somewhere in `root`.
 * `start` leaves `Mark` in its message box.
 */
export function macroOf(host: HTMLElement, root: ParentNode = host.shadowRoot ?? host) {
	const list = () => root.querySelector<OfficeUiVbaMacrosDialog>('office-ui-vba-macros-dialog');
	const bar = () => root.querySelector('office-ui-vba-trust-bar');
	const macro = {
		/** The OK button of the message box. */
		ok: () =>
			[root, document]
				.map((place) => place.querySelector('office-ui-vba-msgbox'))
				.find(Boolean)
				?.shadowRoot?.querySelector<HTMLButtonElement>('button'),
		/** Enable Content on the trust bar, then the Macros dialog. */
		trust() {
			bar()!.dispatchEvent(new CustomEvent(VBA_TRUST_EVENTS.enable));
			requestVbaCommand(host, 'macros');
		},
		canRun: () => list()?.model.canRun === true,
		run() {
			const entry = list()!.model.macros.find(({ qualifiedName }) =>
				qualifiedName.endsWith('.Mark'),
			);
			list()!.open = false;
			list()!.dispatchEvent(new CustomEvent(VBA_MACROS_EVENTS.run, { detail: { macro: entry } }));
		},
		async enable() {
			await expect.poll(bar, SLOW).toBeTruthy();
			macro.trust();
			await expect.poll(macro.canRun, SLOW).toBe(true);
		},
		async start() {
			await macro.enable();
			macro.run();
			await expect.poll(macro.ok, SLOW).toBeTruthy();
		},
	};
	return macro;
}

/** Time for whatever does not wait to go on. */
export const pause = () => new Promise((resolve) => setTimeout(resolve, 30));

/** `write` ends only after the macro of `host`, which is ended here. */
export async function endsAfter<T>(
	macro: Pick<ReturnType<typeof macroOf>, 'ok'>,
	write: () => Promise<T>,
): Promise<T> {
	const settled = vi.fn();
	const written = write();
	void written.then(settled, settled);
	await pause();
	expect(settled).not.toHaveBeenCalled();
	macro.ok()!.click();
	return written;
}
