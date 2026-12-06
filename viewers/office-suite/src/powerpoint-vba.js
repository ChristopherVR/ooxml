import { ProductVba } from 'ooxml-ui/vba/product';

const PRESENTATION_PART = 'ppt/presentation.xml';

export function presentationVba(host, doc, { locale, readOnly, changed, notice }) {
	const notices = host.ownerDocument.createElement('div');
	const macroFormat = /\.(pptm|ppsm|potm)$/i.test(doc.name);
	host.setAttribute('data-office-vba', '');
	host.prepend(notices);
	const manager = new ProductVba(host, () => ({
		product: 'powerpoint',
		appName: 'Microsoft PowerPoint',
		dialogs: host,
		notices,
		fileName: () => doc.name,
		locale,
		readOnly,
		onChange: changed,
		onNotice: notice,
	}));
	return {
		async save(viewer) {
			const format = macroFormat || manager.savedExtension === 'pptm' ? 'pptm' : 'pptx';
			return manager.save(await viewer.save(format));
		},
		saveMacroCopy: (bytes) => manager.save(bytes),
		savedExtension: () => manager.savedExtension || (macroFormat ? 'pptm' : undefined),
		reset(bytes) {
			manager.document(
				{ bytes: () => bytes, options: { mainPart: PRESENTATION_PART } },
				macroFormat,
			);
		},
		dispose() {
			manager.destroy();
			notices.remove();
			host.removeAttribute('data-office-vba');
		},
	};
}
