/** Thrown when a part of the package that loads on first use could not be loaded. */
export class EmailLoadError extends Error {
	override readonly name = 'EmailLoadError';
}

/** Wait for a part loaded on first use; a failed load says what is missing, with its cause. */
export async function onDemand<T>(part: Promise<T>, what: string): Promise<T> {
	try {
		return await part;
	} catch (cause) {
		throw new EmailLoadError(`${what} could not be loaded.`, { cause });
	}
}
