/** What only the PowerPoint editor needs of the suite. `editors.js` loads it with the viewer. */
export { hasUntrustedVbaProject } from 'ooxml-core/embedding';
export { commentReadState } from './comment-read-state.js';
export { presentationLoads } from './presentation-loads.js';

/** PowerPoint's dictionary for `locale` (English is built in). */
export async function pptxMessages(locale) {
	if (!locale || locale === 'en') return undefined;
	const loaders = {
		fr: () => import('pptx-viewer-locales/fr'),
		es: () => import('pptx-viewer-locales/es'),
		de: () => import('pptx-viewer-locales/de'),
		'zh-CN': () => import('pptx-viewer-locales/zh-CN'),
		ja: () => import('pptx-viewer-locales/ja'),
		ko: () => import('pptx-viewer-locales/ko'),
	};
	const module = await loaders[locale]?.();
	return module && Object.values(module).find((value) => value && typeof value === 'object');
}
