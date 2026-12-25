import type { CloudOpenedFile } from 'ooxml-core/embedding';
import { describe, expect, it, vi } from 'vitest';

import { DEFAULT_CLOUD_FILES_LABELS } from '../../files/cloud-files-labels';
import { DEFAULT_CONNECTED_SERVICES_LABELS } from '../../files/connected-services';
import { translationsEn } from '../i18n';
import {
	cloudFilesLabels,
	createCloudDocumentController,
	connectedServicesLabels,
	hasNamedSaveTarget,
	resolveCloudDocumentView,
	openPlacesLabels,
} from './cloud-open';

const storage = { save: vi.fn() };
const file = (canEdit: boolean): CloudOpenedFile => ({
	entry: { id: 'd!1', name: 'Deck.pptx', type: 'file', kind: 'pptx' },
	kind: 'pptx',
	fileName: 'Deck.pptx',
	bytes: new Uint8Array([1]),
	canEdit,
	storage,
});

describe('open places labels', () => {
	it('adds the place tab labels to the cloud browser labels', () => {
		const labels = openPlacesLabels((key) =>
			key === 'pptx.backstage.thisDevice'
				? 'Dieses Geraet'
				: key === 'pptx.backstage.places'
					? 'Orte'
					: key,
		);
		expect(labels.thisDevice).toBe('Dieses Geraet');
		expect(labels.places).toBe('Orte');
		expect(labels.signIn).toBe('Sign in');
	});
});

describe('connected services labels', () => {
	const translate = (key: string, params?: Record<string, string | number>): string =>
		(translationsEn[key as keyof typeof translationsEn] ?? key).replace(
			/\{\{(\w+)\}\}/g,
			(_, name: string) => String(params?.[name] ?? ''),
		);

	it('has a dictionary entry for every label of the element', () => {
		for (const name of Object.keys(DEFAULT_CONNECTED_SERVICES_LABELS)) {
			const key = `pptx.cloudFiles.connected${name.charAt(0).toUpperCase()}${name.slice(1)}`;
			expect(translationsEn).toHaveProperty(key);
		}
	});

	it('translates the labels and hands the element its {provider} placeholder back', () => {
		const labels = connectedServicesLabels(translate);
		expect(labels).toEqual(DEFAULT_CONNECTED_SERVICES_LABELS);
		expect(labels.failed).toContain('{provider}');
	});

	it('translates a label and falls back to English for a missing key', () => {
		expect(connectedServicesLabels((key) => key)).toEqual(DEFAULT_CONNECTED_SERVICES_LABELS);
		const german = connectedServicesLabels((key) =>
			key.endsWith('connectedHeading') ? 'Dienste' : key,
		);
		expect(german.heading).toBe('Dienste');
		expect(german.connect).toBe('Connect');
	});
});

describe('cloud files labels', () => {
	it('has a dictionary entry for every label of the element', () => {
		for (const name of Object.keys(DEFAULT_CLOUD_FILES_LABELS)) {
			expect(translationsEn).toHaveProperty(`pptx.cloudFiles.${name}`);
		}
	});

	it('hands the element its own placeholders back', () => {
		const translate = (key: string, params?: Record<string, string | number>): string =>
			(translationsEn[key as keyof typeof translationsEn] ?? key).replace(
				/\{\{(\w+)\}\}/g,
				(_, name: string) => String(params?.[name] ?? ''),
			);
		const labels = cloudFilesLabels(translate);
		expect(labels.signInHeading).toBe('Sign in to {provider}');
		expect(labels.openingPercent).toBe('Opening {name} ({percent}%)');
		expect(labels).toEqual(DEFAULT_CLOUD_FILES_LABELS);
	});

	it('falls back to English for a missing key', () => {
		expect(cloudFilesLabels((key) => key).signIn).toBe('Sign in');
	});
});

describe('cloud document', () => {
	const host = {
		storage: undefined,
		canEdit: true,
		fileName: 'host.pptx',
		filePath: 'host/path',
	};

	it('leaves the host values alone without a cloud file', () => {
		expect(resolveCloudDocumentView(null, host)).toBe(host);
	});

	it('routes saving to the file storage and takes its name', () => {
		const view = resolveCloudDocumentView(file(true), host);
		expect(view.storage).toBe(storage);
		expect(view.fileName).toBe('Deck.pptx');
		expect(view.canEdit).toBe(true);
	});

	it('lets the stricter edit right win', () => {
		expect(resolveCloudDocumentView(file(false), host).canEdit).toBe(false);
		expect(resolveCloudDocumentView(file(true), { ...host, canEdit: false }).canEdit).toBe(false);
	});

	it('remembers the file until another document is loaded', () => {
		const controller = createCloudDocumentController();
		const listener = vi.fn();
		controller.subscribe(listener);
		const opened = file(true);
		controller.open(opened);
		expect(controller.getSnapshot().file).toBe(opened);
		controller.clear();
		expect(controller.getSnapshot().file).toBeNull();
		controller.clear();
		expect(listener).toHaveBeenCalledTimes(2);
	});

	it('lets go of the cloud file and of the host file for a new document', async () => {
		const save = vi.fn(async () => undefined);
		const keyedHost = { ...host, storage: { save } };
		const controller = createCloudDocumentController();
		controller.open(file(true));
		controller.startNew(keyedHost);
		const { file: open, created } = controller.getSnapshot();
		expect(open).toBeNull();
		const view = resolveCloudDocumentView(open, keyedHost, created);
		expect(view.canEdit).toBe(true);
		expect(view.fileName).toBeUndefined();
		expect(view.filePath).toMatch(/^new:.+\/presentation\.pptx$/);
		expect(view.filePath).toBe(view.newDocument);
		// File > Save must not reach the host as a save of the file it knows.
		await view.storage!.save(new Uint8Array([1]), {
			fileName: 'presentation.pptx',
			mimeType: 'x',
			reason: 'save',
		});
		expect(save).toHaveBeenCalledWith(
			new Uint8Array([1]),
			expect.objectContaining({ reason: 'saveAs' }),
		);
		expect(resolveCloudDocumentView(open, keyedHost, created).storage).toBe(view.storage);
	});

	it('gives every new document its own key, and none where the old one was not kept', () => {
		const controller = createCloudDocumentController();
		controller.startNew(host);
		const first = controller.getSnapshot().created;
		controller.startNew(host);
		expect(controller.getSnapshot().created?.key).not.toBe(first?.key);
		controller.clear();
		const unkept = { ...host, filePath: undefined };
		controller.startNew(unkept);
		const view = resolveCloudDocumentView(null, unkept, controller.getSnapshot().created);
		expect(view.filePath).toBeUndefined();
		expect(view.newDocument).toBeDefined();
	});

	it('has a place to save to unless it is new or nothing was named', () => {
		const controller = createCloudDocumentController();
		const nothing = { storage: undefined, canEdit: true, fileName: undefined, filePath: undefined };
		expect(hasNamedSaveTarget(resolveCloudDocumentView(null, nothing))).toBe(false);
		expect(hasNamedSaveTarget(resolveCloudDocumentView(null, host))).toBe(true);
		expect(hasNamedSaveTarget(resolveCloudDocumentView(file(true), nothing))).toBe(true);
		controller.startNew(host);
		const { created } = controller.getSnapshot();
		expect(hasNamedSaveTarget(resolveCloudDocumentView(null, host, created))).toBe(false);
	});

	it('ends when another document loads, not when the host renames the replaced file', () => {
		const controller = createCloudDocumentController();
		controller.startNew(host);
		const { created } = controller.getSnapshot();
		for (const late of [
			{ ...host, fileName: 'Renamed.pptx' },
			{ ...host, filePath: 'host/late/path' },
		]) {
			expect(resolveCloudDocumentView(null, late, created).newDocument).toBeDefined();
		}
		controller.clear();
		expect(controller.getSnapshot().created).toBeUndefined();
	});

	describe('once a new document was saved', () => {
		const meta = { fileName: 'presentation.pptx', mimeType: 'x', reason: 'save' as const };
		const save = async (result: { fileName?: string; keepOriginal?: boolean } | undefined) => {
			const storage = { save: vi.fn(async () => result) };
			const keyedHost = { ...host, storage };
			const controller = createCloudDocumentController();
			controller.startNew(keyedHost);
			const view = (values = keyedHost) =>
				resolveCloudDocumentView(null, values, controller.getSnapshot().created);
			const key = view().documentKey;
			await view().storage!.save(new Uint8Array([1]), meta);
			return { controller, storage, keyedHost, view, key };
		};

		it('takes the name the storage reported, and saves there plainly', async () => {
			const { storage, view, key } = await save({ fileName: ' New deck.pptx ' });
			expect(view()).toMatchObject({ fileName: 'New deck.pptx', filePath: key, documentKey: key });
			expect(view().newDocument).toBeUndefined();
			await view().storage!.save(new Uint8Array([2]), { ...meta, fileName: 'New deck.pptx' });
			expect(storage.save).toHaveBeenLastCalledWith(
				new Uint8Array([2]),
				expect.objectContaining({ fileName: 'New deck.pptx', reason: 'save' }),
			);
		});

		it.each([undefined, {}, { fileName: ' ' }])(
			'is the file it was saved as when the storage reported %j',
			async (result) => {
				const { storage, view } = await save(result);
				expect(view().newDocument).toBeUndefined();
				expect(view().fileName).toBe('presentation.pptx');
				await view().storage!.save(new Uint8Array([2]), meta);
				expect(storage.save).toHaveBeenLastCalledWith(
					new Uint8Array([2]),
					expect.objectContaining({ reason: 'save' }),
				);
			},
		);

		it('still has no file when the storage kept the original', async () => {
			const { view } = await save({ fileName: 'Copy.pptx', keepOriginal: true });
			expect(view().newDocument).toBeDefined();
			expect(view().fileName).toBeUndefined();
		});

		it('still has no file after a separate copy or a rejected save', async () => {
			const rejected = new Error('canceled');
			const storage = {
				save: vi.fn(async () => undefined as void).mockRejectedValueOnce(rejected),
			};
			const keyedHost = { ...host, storage };
			const controller = createCloudDocumentController();
			controller.startNew(keyedHost);
			const view = () =>
				resolveCloudDocumentView(null, keyedHost, controller.getSnapshot().created);
			await expect(view().storage!.save(new Uint8Array([1]), meta)).rejects.toBe(rejected);
			expect(view().newDocument).toBeDefined();
			await view().storage!.save(new Uint8Array([1]), { ...meta, keepOriginal: true });
			expect(view().newDocument).toBeDefined();
		});

		it('takes the name of a later Save As, and keeps its storage between them', async () => {
			const { storage, view } = await save({ fileName: 'First.pptx' });
			const named = view().storage!;
			storage.save.mockResolvedValue({ fileName: 'Second.pptx' });
			await named.save(new Uint8Array([2]), { ...meta, reason: 'saveAs' });
			expect(view().fileName).toBe('Second.pptx');
			expect(view().storage).toBe(named);
			storage.save.mockResolvedValue({ fileName: 'Copy.pptx', keepOriginal: true });
			await named.save(new Uint8Array([3]), { ...meta, reason: 'saveAs' });
			expect(view().fileName).toBe('Second.pptx');
			storage.save.mockResolvedValue(undefined);
			await named.save(new Uint8Array([4]), { ...meta, fileName: 'Third.ppsx', reason: 'saveAs' });
			expect(view().fileName).toBe('Third.ppsx');
		});

		it('calls the other methods on the storage itself', async () => {
			class PrivateStorage {
				#open = { bytes: new Uint8Array([7]), fileName: 'Seven.pptx' };
				async save(): Promise<void> {}
				async open() {
					return this.#open;
				}
			}
			const keyedHost = { ...host, storage: new PrivateStorage() };
			const controller = createCloudDocumentController();
			controller.startNew(keyedHost);
			const { storage } = resolveCloudDocumentView(
				null,
				keyedHost,
				controller.getSnapshot().created,
			);
			expect((await storage!.open!())?.fileName).toBe('Seven.pptx');
			expect(storage!.readRecovery).toBeUndefined();
		});

		it('hands over to a host that follows with that name, for good', async () => {
			const { keyedHost, view } = await save({ fileName: 'New deck.pptx' });
			expect(view({ ...keyedHost, fileName: 'Renamed.pptx' }).fileName).toBe('New deck.pptx');
			const followed = { ...keyedHost, fileName: 'New deck.pptx', filePath: 'host/new' };
			expect(view(followed)).toBe(followed);
			const later = { ...followed, fileName: 'Renamed later.pptx' };
			expect(view(later)).toBe(later);
		});

		it('ignores a save that lands after the next New', async () => {
			let finish: (result: { fileName: string }) => void = () => undefined;
			const storage = {
				save: () =>
					new Promise<{ fileName: string }>((resolve) => {
						finish = resolve;
					}),
			};
			const keyedHost = { ...host, storage };
			const controller = createCloudDocumentController();
			controller.startNew(keyedHost);
			const saved = resolveCloudDocumentView(
				null,
				keyedHost,
				controller.getSnapshot().created,
			).storage!.save(new Uint8Array([1]), meta);
			controller.startNew(keyedHost);
			finish({ fileName: 'First.pptx' });
			await saved;
			expect(controller.getSnapshot().created?.savedName).toBeUndefined();
		});
	});

	describe('when the host passes content', () => {
		const output = () => new Uint8Array([80, 75, 3, 4]);

		it.each(['new', 'cloud'])('keeps the %s document for its own bytes', async (kind) => {
			const controller = createCloudDocumentController();
			if (kind === 'new') controller.startNew(host);
			else controller.open(file(true));
			const before = controller.getSnapshot();
			const bytes = await controller.track(async () => output());
			expect(controller.hostContent(bytes)).toBe(true);
			expect(controller.hostContent(bytes.buffer)).toBe(true);
			expect(controller.hostContent(output())).toBe(true);
			expect(controller.getSnapshot()).toBe(before);

			expect(controller.hostContent(new Uint8Array([80, 75, 3, 5]))).toBe(false);
			expect(controller.getSnapshot()).toEqual({ file: null });
		});

		it('takes the bytes of the replaced document as another document', async () => {
			const controller = createCloudDocumentController();
			controller.startNew(host);
			let finish: (bytes: Uint8Array) => void = () => undefined;
			const old = controller.track(
				() =>
					new Promise<Uint8Array>((resolve) => {
						finish = resolve;
					}),
			);
			controller.startNew(host);
			finish(output());
			expect(controller.hostContent(await old)).toBe(false);
			expect(controller.getSnapshot().created).toBeUndefined();
		});

		it('keeps a picked document picked for its own bytes, until it is saved', async () => {
			const controller = createCloudDocumentController();
			expect(controller.isPicked()).toBe(false);
			controller.clear();
			expect(controller.isPicked()).toBe(true);
			const bytes = await controller.track(async () => output());
			expect(controller.hostContent(bytes)).toBe(true);
			expect(controller.isPicked()).toBe(true);
			controller.savedAs('Host.pptx');
			expect(controller.isPicked()).toBe(false);

			controller.clear();
			expect(controller.hostContent(output())).toBe(false);
			expect(controller.isPicked()).toBe(false);
			for (const replace of [() => controller.open(file(true)), () => controller.startNew(host)]) {
				controller.clear();
				replace();
				expect(controller.isPicked()).toBe(false);
			}
		});

		it('takes no content as no document', () => {
			const controller = createCloudDocumentController();
			controller.startNew(host);
			expect(controller.hostContent(null)).toBe(false);
			expect(controller.getSnapshot().created).toBeUndefined();
		});
	});
});
