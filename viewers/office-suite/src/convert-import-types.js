// These are picker inputs only. The library stores the resulting Office copy.
const readers = {
	'.doc': 'doc',
	'.rtf': 'rtf',
	'.odt': 'odt',
	'.ott': 'odt',
	'.fodt': 'fodt',
	'.pdf': 'pdf',
	'.csv': 'csv',
	'.tsv': 'tsv',
	'.ods': 'ods',
	'.ots': 'ods',
	'.fods': 'fods',
	'.ppt': 'ppt',
	'.odp': 'odp',
};

export const importExtensions = Object.keys(readers);

export function importType(name) {
	const extension = name.slice(name.lastIndexOf('.')).toLowerCase();
	return Object.hasOwn(readers, extension) ? readers[extension] : undefined;
}

export const canConvertImport = (name) => Boolean(importType(name));
