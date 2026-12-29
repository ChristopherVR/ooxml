# Corner rounding

> Since 2026-12-29 every outline is rounded, not only the ones admitted below: the rules measured for other
> angles, curves, several parts and closed outlines are in `src/core/visio/__fixtures__/outlines-native.md`, and the code is
> `src/core/visio/rounded-corners.ts`. The order of the corners described here is part of those rules.

## Primary semantics

Microsoft's [Rounding cell reference](https://learn.microsoft.com/en-us/office/client-developer/visio/rounding-cell-line-format-section)
and [MS-VSDX 2.4.4.298](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/378bcccc-bf84-46e8-a63a-0f9881f84ac2)
define a saved radius in internal inches, applied at contiguous path segments.
For perpendicular line segments with sufficient room, a tangent circular quarter
arc has that radius and tangent distances equal to that radius. The implementation
uses this geometric construction without changing cached endpoints or transforms.

Microsoft's [Cutting Corners](https://techcommunity.microsoft.com/blog/microsoft_365blog/cutting-corners/237250)
explains that close vertices reduce rounding and coincident vertices can suppress
it. It does not establish an exact short-segment radius allocation algorithm.
A corner on a repeated vertex stays sharp. On 2026-10-07, local Visio 16.0
SVG exports established an ordered clamping rule for the admitted open orthogonal
line chains. The first incoming segment reserves half its length. Later incoming
segments offer their length minus the preceding corner's allocated radius;
forward collinear vertices allocate zero. Every outgoing segment reserves half
its length. Each corner takes the minimum of these two allowances and the saved
radius. Allocation follows source traversal, so reversing a path can change its
radii. This rule is inferred from measured native output, not specified by the
Rounding reference.

On 2026-12-28 the same was measured for corners at any angle and for closed
outlines (`corner-rounding-native.md` next to the fixtures). What is allocated is
the tangent distance, `radius * tan(turn / 2)`, which equals the radius at a right
angle. The corner that closes an outline is allocated last, from what its
neighbors have left on both sides.

## Admission and preservation

Each visible Geometry section is considered independently and needs finite valid
cached coordinates. Corners at arcs, ellipses, polylines and NURBS are rounded too
(`outlines-native.md` next to the fixtures). In a section with several parts each
part is rounded as an open line, as in Visio, and only the first line of the section
gives half its length as an incoming one. Points less than 8e-7 inches apart close an
outline. Collinear, reversed and repeated vertices are
preserved and stay sharp. Every other corner consumes its allocated tangent
distance along each adjacent source segment. Short segments reduce the radius
instead of discarding all rounding. Subprecision radii and serialized tangent
collapse are declined.

Sections with invalid coordinates retain their original path and a diagnostic.
NoFill/NoLine/NoShow behavior, source transforms, endpoint cells, master inheritance,
and relative-coordinate normalization remain on the existing paths. Each extra
arc is charged against the package geometry-command limit. Work and memory are
linear in the already budgeted source rows; there is no quadratic corner search.

## Hash-pinned real corpus

External Apache POI revision `732120980140d5ed64b482c470e0b625cdb1ab15`,
`test-data/diagram/60973.vsdx`, SHA-256
`c61ca252ea251262f81b18fb0e461c50797bf4b148b2c01448792447ada51f03`.
No fixture bytes are redistributed. Run the optional test with
`VISIO_THEME_CORPUS_DIR` pointing to the external fixtures directory.

Masters 28 and 36 (master26.xml and master31.xml, root shape 5) save Rounding
0.07874015748031496 inches (2 mm). Page ID 4 shapes 814, 830, 835, 857 and page ID 7
shape 293 now contain 14 circular corner arcs. The corpus test checks all five
shapes, source endpoints, inherited radius, fill/stroke, and diagnostics. Shape 830
has an independently computed two-arc tangent regression: the intermediate segment
0.15890284960748251 inches exceeds twice the saved radius 0.15748031496062992.
Page ID 4 shape 825 now adds two arcs of radius 0.052876622 inches. Its native SVG
export has radius 3.80712 points (0.052876667 inches at the export's precision).
Page ID 7 shape 149 adds two arcs of radius 0.003718285 inches from its saved
geometry. Native Visio reroutes that connector on opening the drawing, producing
a straight path, so its saved-cache improvement is not native visual equivalence.
The corpus regression now covers seven shapes and eighteen cached corners.
Other straight or near-duplicate connectors remain outside the improvement count.

## Reproducing the native checks

On Windows with Microsoft Visio installed, run
`./scripts/office/visio/verify-visio-rounding.ps1`. It creates its own invisible Visio instance,
authors nine explicit MoveTo/LineTo shapes, asserts native exported arc radii,
and saves SVG exports, a VSDX and `evidence.json` to a new temporary directory.
It does not attach to an existing Visio session. Set `VISIO_NATIVE_ROUNDING_DIR`
to that directory and run the core's `visio/orthogonal-clamping-native.test.ts`
to check native save and parser normalization against the same SVG radii.

Cases include a shared short segment, endpoint reservations, unequal neighboring
space in both traversal directions, two short endpoints, three dependent corners,
a forward collinear vertex and unaffected later corners. Generated analytic tests
also cover reflection, translation, relative rows, precision rejection and command
budgets. Native checks establish the measured radius subset for Visio 16.0; they
do not establish pixel parity, live glue/rerouting, general polygons, curved-path
rounding, compressed PolylineTo rounding, or other Visio versions.

Generated analytic tests check tangent orthogonality, radius, turn sweep,
reflection, translation, traversal reversal, exact fit, endpoint preservation,
relative coordinates, malformed/nonfinite/extreme values, multiple sections,
curves, command budgets and unchanged shape metadata. These are geometric and
source-normalization evidence, not native Visio pixel equivalence. SVG/raster
smoke checks, when performed downstream, are secondary renderer evidence only.
