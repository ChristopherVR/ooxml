import { croppedBackgroundDeck } from '../support/cropped-background-deck';
const output = process.argv[2];
if (!output) throw new Error('Supply an output path for the synthetic deck');
const geometry = process.argv[3] ?? 'source';
if (geometry !== 'source' && geometry !== 'destination' && geometry !== 'offset')
	throw new Error('Use source, destination or offset geometry');
await Bun.write(output, await croppedBackgroundDeck(geometry));
