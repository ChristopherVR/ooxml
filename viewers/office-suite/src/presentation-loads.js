/**
 * What became of each load of the PowerPoint viewer. Its `loadFile()` resolves either way, and a
 * long presentation can be edited before the rest of it has loaded, so the callbacks tell: the
 * first slides are `editable`, all of it is `loaded`, or the load failed and the edited slides
 * stayed open (`incomplete`). `report` gets the errors of everything but the load itself.
 */
export function presentationLoads({ editable, loaded, report }) {
	let loading = false;
	let whole = false;
	let incomplete = false;
	const errors = [];
	return {
		callbacks: {
			onLoad: () => {
				whole = true;
				loaded();
			},
			onPartialLoad: (state) => {
				if (state === 'incomplete') incomplete = true;
				else editable();
			},
			onError: (_message, error) => {
				if (loading) errors.push(error);
				else report(error);
			},
		},
		incomplete: () => incomplete,
		/** Runs `loadFile`; resolves to whether the whole presentation is there. */
		async run(loadFile) {
			loading = true;
			whole = incomplete = false;
			errors.length = 0;
			try {
				await loadFile();
			} finally {
				loading = false;
			}
			// The error of a failed load comes last; those before it are of commands used meanwhile.
			for (const error of whole ? errors : errors.slice(0, -1)) report(error);
			return whole;
		},
	};
}
