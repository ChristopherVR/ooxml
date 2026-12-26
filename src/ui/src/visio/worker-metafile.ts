import type { VisioMetafileTreeConverter } from 'ooxml-core/visio';

type Converter = VisioMetafileTreeConverter & Required<Pick<VisioMetafileTreeConverter, 'toPng'>>;

/** Load the bundled metafile decoder only if a supported picture reaches the converter. */
export const convertVisioMetafile: Converter = Object.assign(
	async (...args: Parameters<VisioMetafileTreeConverter>) => {
		const { convertMetafileToSvgTree } = await import('emf-converter');
		return convertMetafileToSvgTree(...args);
	},
	{
		toPng: async (...[bytes, options]: Parameters<Converter['toPng']>) => {
			const { convertMetafile } = await import('emf-converter');
			return (await convertMetafile(bytes, { ...options, format: 'png' }))?.data ?? null;
		},
	},
);
