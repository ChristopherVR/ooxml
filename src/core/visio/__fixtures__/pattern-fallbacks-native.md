# Custom patterns chosen by a fallback

![Visio 16 PNG export of the twelve pairs of lines](pattern-fallbacks-native.png)

`scripts/office/visio/record-visio-pattern-pages.ps1 -Fallbacks -OutputDirectory dist/native-fallback`
draws these shapes in Visio 16.0. The VSDX and the 144 dpi PNG contain no third-party content.

The left line turns twice and carries eleven red peaks. The right line follows two arcs and
carries six red scallops. Row 0 names each master directly. Visio draws the other rows the
same way except for the two plain controls in rows 9 and 10.

1. `GUARD(THEMEVAL("LinePattern",...))` takes the pattern of a line on the second page.
2. `IFERROR` takes that pattern when a cell on the second page has a saved `#DIV/0!` error.
3. `IFERROR` takes that pattern when the first argument is `1/0`.
4. `USE(IFERROR(...,"Missing"))` takes the saved name from the second page.
5. `USE(IFERROR(...))` takes the name from the second argument after the saved error.
6. `IFERROR(IF(1/0,1,1),...)` catches a failed condition.
7. `USE(IFERROR(CHAR(0),...))` catches an invalid character in the name.
8. `IFERROR(USE(CHAR(0)),...)` catches the same error outside `USE`.
9. Adding 1 to the cell from row 2 gives the solid line pattern 1.
10. Adding 254 gives 254 without a master. Both lines stay plain.
11. Dividing 1 by the saved zero raises a new error and selects the fallback pattern.

The second page saves `User.Unavailable` with `E="#DIV/0!"` and `V="0"`. A direct test sees
the error. Arithmetic uses the saved value. `pattern-pages-native.test.ts` checks the paths
and ink against row 0, checks the plain controls and follows a reference back from the second
page. Only output was measured.
