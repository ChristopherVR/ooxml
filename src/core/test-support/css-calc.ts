/**
 * The numbers of a CSS value such as `calc(1px * max(0, var(--a, 2) - 1)) 3px`, for tests of widths that
 * a browser works out. Knows + - * /, `calc`, `max`, `min`, `px` and `var` with a fallback.
 */
export function cssNumbers(text: string, variables: Readonly<Record<string, number>>): number[] {
	const tokens =
		text.replace(/(\d)px/g, '$1').match(/--[\w-]+|[a-z]+|[\d.]+(?:e[-+]?\d+)?|[-+*/(),]/g) ?? [];
	let at = 0;
	const take = (token: string) => {
		if (tokens[at++] !== token) throw new Error(`Expected ${token} in ${text}`);
	};
	const factor = (): number => {
		const token = tokens[at++]!;
		if (token === '-') return -factor();
		if (/^[\d.]/.test(token)) return Number(token);
		if (token !== '(') take('(');
		if (token === 'var') {
			const name = tokens[at++]!;
			let value = variables[name];
			if (tokens[at] === ',') {
				at++;
				const fallback = sum();
				value ??= fallback;
			}
			take(')');
			if (value === undefined) throw new Error(`${name} is not set.`);
			return value;
		}
		const values = [sum()];
		while (tokens[at] === ',') {
			at++;
			values.push(sum());
		}
		take(')');
		return token === 'max'
			? Math.max(...values)
			: token === 'min'
				? Math.min(...values)
				: values[0]!;
	};
	const product = (): number => {
		let value = factor();
		while (tokens[at] === '*' || tokens[at] === '/')
			value = tokens[at++] === '*' ? value * factor() : value / factor();
		return value;
	};
	const sum = (): number => {
		let value = product();
		while (tokens[at] === '+' || tokens[at] === '-')
			value = tokens[at++] === '+' ? value + product() : value - product();
		return value;
	};
	const numbers: number[] = [];
	while (at < tokens.length) numbers.push(sum());
	return numbers;
}
