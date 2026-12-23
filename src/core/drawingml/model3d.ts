export const MODEL3D_URI = 'http://schemas.microsoft.com/office/drawing/2017/model3d';
export const MODEL3D_REL = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d';
export const GLB_MIME = 'model/gltf-binary';
/** Content type used by native Office packages. */
export const GLB_PART_CONTENT_TYPE = 'model/gltf.binary';

/** Both numbers of a ratio stay below this, so a reader with 32-bit integers takes them. */
const MAX_RATIO_TERM = 2e9;

/** `n` and `d` of a `CT_PositiveRatio`, to six digits; anything but a positive number is 1. */
function ratioAttributes(value: number): string {
	const ratio = value > 0 && value < Infinity ? value : 1;
	const factor = Math.max(ratio, 1 / ratio);
	const large = Math.min(1e6 * factor, MAX_RATIO_TERM);
	const small = Math.max(1, Math.round(large / factor));
	const [n, d] = ratio >= 1 ? [Math.round(large), small] : [small, Math.round(large)];
	return `n="${n}" d="${d}"`;
}

/**
 * Default camera and scene, using the public MS-ODRAWXML CT_Model3D child order. The camera frames
 * a model about one metre across; `metersPerModelUnit` brings one of another size to that.
 */
export function defaultModel3DSceneXml(posterRid?: string, metersPerModelUnit = 1): string {
	const poster = posterRid
		?.replaceAll('&', '&amp;')
		.replaceAll('"', '&quot;')
		.replaceAll('<', '&lt;');
	const raster = poster
		? `<am3d:raster rName="ooxml-core" rVer="1"><am3d:blip r:embed="${poster}"/></am3d:raster>`
		: '';
	return [
		'<am3d:camera><am3d:pos x="0" y="0" z="66519324"/><am3d:up dx="0" dy="36000000" dz="0"/>',
		'<am3d:lookAt x="0" y="0" z="0"/><am3d:perspective fov="2700000"/></am3d:camera>',
		`<am3d:trans><am3d:meterPerModelUnit ${ratioAttributes(metersPerModelUnit)}/>`,
		'<am3d:preTrans dx="0" dy="0" dz="0"/>',
		'<am3d:scale><am3d:sx n="1000000" d="1000000"/><am3d:sy n="1000000" d="1000000"/>',
		'<am3d:sz n="1000000" d="1000000"/></am3d:scale><am3d:rot/><am3d:postTrans dx="0" dy="0" dz="0"/>',
		'</am3d:trans>',
		raster,
		'<am3d:objViewport viewportSz="3888064"/>',
		'<am3d:ambientLight><am3d:clr><a:scrgbClr r="50000" g="50000" b="50000"/></am3d:clr>',
		'<am3d:illuminance n="500000" d="1000000"/></am3d:ambientLight>',
	].join('');
}
