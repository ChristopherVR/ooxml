import { growingFloat64 } from './grow';
import {
	damaged,
	MODEL_IMPORT_LIMITS,
	tooLarge,
	type ImportLosses,
	type SourceModel,
} from './source-model';
import { finiteNumber, lineWords, textLines } from './text-lines';

const BINARY_HEADER = 84;
const BINARY_FACET = 50;

/**
 * Reads stereolithography triangles, text or binary. The format names neither a unit nor an up
 * axis; millimetres with z up is what the printing and CAD programs that write it use. The normals
 * it stores repeat the winding, so they are worked out again from the corners.
 */
export function readStl(bytes: Uint8Array, losses: ImportLosses): SourceModel {
	const positions = isBinary(bytes) ? readBinary(bytes, losses) : readText(bytes);
	const corners = Uint32Array.from({ length: positions.length / 3 }, (_, i) => i);
	return {
		placements: [{ mesh: { positions, corners } }],
		materials: [],
		textures: [],
		metresPerUnit: 0.001,
		up: 'z',
	};
}

/** Some binary files also start with "solid", so the size the triangle count gives decides. */
function isBinary(bytes: Uint8Array): boolean {
	if (bytes.length >= BINARY_HEADER) {
		const count = new DataView(bytes.buffer, bytes.byteOffset).getUint32(80, true);
		if (bytes.length === BINARY_HEADER + count * BINARY_FACET) return true;
	}
	const start = new TextDecoder('latin1').decode(bytes.subarray(0, 256)).trimStart();
	return !/^solid\b/i.test(start);
}

function readBinary(bytes: Uint8Array, losses: ImportLosses): Float64Array {
	if (bytes.length < BINARY_HEADER) return damaged('The STL file is cut short.');
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const count = view.getUint32(80, true);
	if (BINARY_HEADER + count * BINARY_FACET > bytes.length)
		return damaged('The STL file is cut short.');
	if (count > MODEL_IMPORT_LIMITS.triangles) tooLarge('The model has too many triangles.');
	// Programs keep colours in this header and the facet's spare bytes, in ways that disagree.
	const header = new TextDecoder('latin1').decode(bytes.subarray(0, 80));
	if (header.includes('COLOR=')) losses.materials = true;
	const positions = new Float64Array(count * 9);
	for (let facet = 0; facet < count; facet++) {
		const start = BINARY_HEADER + facet * BINARY_FACET + 12;
		for (let i = 0; i < 9; i++) {
			const value = view.getFloat32(start + i * 4, true);
			if (!Number.isFinite(value)) damaged('The STL file holds a number that is not finite.');
			positions[facet * 9 + i] = value;
		}
	}
	return positions;
}

function readText(bytes: Uint8Array): Float64Array {
	const positions = growingFloat64(MODEL_IMPORT_LIMITS.triangles * 9, 'triangles');
	let corners = 0;
	let inFacet = false;
	for (const line of textLines(new TextDecoder().decode(bytes))) {
		const words = lineWords(line);
		switch (words[0]?.toLowerCase()) {
			case 'facet':
				if (inFacet) damaged('An STL facet does not end.');
				inFacet = true;
				corners = 0;
				break;
			case 'vertex':
				if (!inFacet || ++corners > 3 || words.length < 4)
					damaged('An STL facet does not have three corners.');
				for (let i = 1; i <= 3; i++) positions.push(finiteNumber(words[i]));
				break;
			case 'endfacet':
				if (!inFacet || corners !== 3) damaged('An STL facet does not have three corners.');
				inFacet = false;
				break;
		}
	}
	if (inFacet) damaged('The STL file is cut short.');
	return positions.view();
}
