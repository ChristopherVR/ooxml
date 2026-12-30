// Keep the engines and their chunk lists out of the library's first download.
export async function buildStarter(item) {
	switch (item.kind) {
		case 'docx':
			return (await import('./starters-word.js')).makeDocument(item);
		case 'pptx':
			return (await import('./starters-slides.js')).makePresentation(item);
		case 'xlsx':
			return (await import('./starters-workbook.js')).makeWorkbook(item);
		case 'vsdx': {
			const { createTemplateVsdx } = await import('ooxml-core/visio/ui');
			return createTemplateVsdx(item.id);
		}
		default:
			throw new Error('Unknown starter format.');
	}
}
