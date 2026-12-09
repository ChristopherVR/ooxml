import { croppedBackgroundDeck } from '../support/cropped-background-deck';
const output = process.argv[2];
if (!output) throw new Error('Supply an output path for the synthetic deck');
await Bun.write(output, await croppedBackgroundDeck());
