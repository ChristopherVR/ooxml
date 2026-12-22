export type PowerPointErrorCode =
	| 'InvalidArgument'
	| 'ItemNotFound'
	| 'SlideNotFound'
	| 'InvalidOperation'
	| 'PropertyNotLoaded'
	| 'ValueNotLoaded'
	| 'NotSupported'
	| 'LimitExceeded'
	| 'GeneralException';

/** An error of the object model. `call` names the queued call that failed, when one did. */
export class PowerPointApiError extends Error {
	override readonly name = 'PowerPointApiError';

	constructor(
		readonly code: PowerPointErrorCode,
		/** The message without the call. */
		readonly detail: string,
		readonly call?: string,
		options?: ErrorOptions,
	) {
		super(call ? `${call}: ${detail}` : detail, options);
	}

	get debugInfo(): { code: PowerPointErrorCode; message: string; errorLocation?: string } {
		return {
			code: this.code,
			message: this.detail,
			...(this.call !== undefined && { errorLocation: this.call }),
		};
	}

	/** Any failure of `call`, as an error that names it. */
	static at(call: string, error: unknown): PowerPointApiError {
		if (error instanceof PowerPointApiError)
			return error.call === undefined
				? new PowerPointApiError(error.code, error.detail, call, { cause: error })
				: error;
		return new PowerPointApiError(
			'GeneralException',
			error instanceof Error ? error.message : String(error),
			call,
			{ cause: error },
		);
	}
}

export const invalid = (message: string) => new PowerPointApiError('InvalidArgument', message);
export const notFound = (message: string) => new PowerPointApiError('ItemNotFound', message);
export const unsupported = (message: string) => new PowerPointApiError('NotSupported', message);
