import { getElementTextContent, type PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import type { VbaOfficeHost } from 'ooxml-core/vba/run';
import { ProductVba } from '../../vba/product';
import { presentationProjects } from './vba-save';

type PowerPointVbaOptions = {
	readonly name: () => string | undefined;
	readonly locale: () => string;
	readonly readOnly: () => boolean;
	readonly slides: () => readonly PptxSlide[];
	readonly onChange: () => void;
};

export async function presentationOfficeHost(
	options: Pick<PowerPointVbaOptions, 'name' | 'slides'>,
): Promise<VbaOfficeHost> {
	const { powerPointVbaHost } = await import('ooxml-core/vba/run');
	return powerPointVbaHost({
		name: () => options.name() ?? '',
		pages: () =>
			options.slides().map((slide, index) => ({
				name: slide.name || `Slide ${index + 1}`,
				...(slide.slideId !== undefined && { id: Number(slide.slideId) }),
				get shapes() {
					return slide.elements.map((shape) => ({
						name: shape.name ?? shape.id,
						title: shape.placeholderType === 'title' || shape.placeholderType === 'ctrTitle',
						...(shape.shapeId !== undefined && { id: Number(shape.shapeId) }),
						...((shape.type === 'shape' || shape.type === 'text') && {
							text: getElementTextContent(shape),
						}),
					}));
				},
			})),
	});
}

/** A binding supplies its root and loaded handler; the document session owns consent and edits. */
export function mountPowerPointVba(host: HTMLElement, options: PowerPointVbaOptions) {
	// The suite can provide its own session for the nested vanilla viewer.
	if (host.closest('[data-office-vba]'))
		return { document(_handler: PptxHandler | null | undefined) {}, dispose() {} };
	const notices = host.ownerDocument.createElement('div');
	host.prepend(notices);
	host.setAttribute('data-office-vba', '');
	const message = host.ownerDocument.createElement('div');
	message.setAttribute('role', 'status');
	notices.append(message);
	let current: PptxHandler | null = null;
	const vba = new ProductVba(
		host,
		() =>
			current && {
				product: 'powerpoint',
				appName: 'Microsoft PowerPoint',
				dialogs: host,
				notices,
				fileName: () => options.name() ?? '',
				locale: options.locale,
				readOnly: options.readOnly,
				onChange: options.onChange,
				onNotice: (notice) => {
					message.textContent = notice;
				},
				officeHost: () => presentationOfficeHost(options),
			},
	);
	const document = (handler: PptxHandler | null | undefined) => {
		if (current === (handler ?? null)) return;
		if (current) presentationProjects.delete(current);
		current = handler ?? null;
		message.textContent = '';
		const descriptor = handler?.getVbaDescriptor();
		const bytes = handler?.getVbaProject();
		const suspicious =
			!!descriptor && (descriptor.suspicious || (descriptor.hasProject && !descriptor.trusted));
		const showTrust = Boolean(bytes || suspicious);
		vba.document(
			showTrust && descriptor
				? {
						suspicious,
						read: async () => {
							const { readVbaProjectBin } = await import('ooxml-core/vba');
							return bytes && descriptor.trusted
								? readVbaProjectBin(bytes, {
										host: 'powerpoint',
										signature: { signed: descriptor.signed, parts: descriptor.relatedParts },
									})
								: { status: 'none' };
						},
					}
				: undefined,
			showTrust,
		);
		if (handler)
			presentationProjects.set(handler, {
				macroEnabled: descriptor?.macroEnabled ?? false,
				prepareSave: (macroEnabled, recovery) =>
					vba.preparePresentationSave(macroEnabled, recovery),
			});
	};
	return {
		document,
		dispose() {
			document(null);
			vba.destroy();
			notices.remove();
			host.removeAttribute('data-office-vba');
		},
	};
}
