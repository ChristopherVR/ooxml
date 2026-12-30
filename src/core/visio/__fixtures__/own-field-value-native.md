# Fields with a value of their own and the text of the master

How Visio 16.0 (build 20625) shows a field whose `Value` and `Format` belong to the shape, while its text is still the one
of the stencil shape. Dimension lines of floor plans are saved like that.

![Visio 16, the renderer before the fix and after it](own-field-value-native.png)

- Visio always calculates the text from `Value` and `Format`. It never shows the saved `<fld>` text, also not when it does
  not know the format: then it shows the plain number.
- `V` is in inches or radians, and `U` is the unit for display. A value without `U` has no unit, whatever the unit of the
  stencil's value is. Visio writes `U` also when it is the same.
- `DL` and `DP` take the unit of the page's `DrawingScale`, read when the file is opened. `DA` is degrees.
- Pictures: `0`, `#`, `,` and `.` for digits, `u` for the unit with the spaces before it, `<,%>`, `<,deg>` and
  `<,FEET/INCH>` to convert, `@+` and `@-` for capital and small letters.
- `FIELDPICTURE` codes: 0 and 1 up to four decimals, 2 to 9 none to three, 10 feet and inches, 11 radians, 12 degrees, 13
  and 14 feet and inches with a fraction, 15 to 18 fractions. The odd codes from 1 to 9, and 16 and 18, write the unit.
- An amount of money names its currency, `V='2.0000EUR' U='CY'`. Under a code Visio writes the currency of the PC with its
  sign (`€ 2,00`) and any other with its code (`1.234,57 USD`), with the decimals of the currency. A number format such as
  `0.00` shows the number only, `u` adds the sign or the code, and `<,$>U` puts it in front. The renderer takes the
  currency of the PC from the region of the `locale`.
- A text under a number format shows nothing. Under a code it is shown, and a number with a unit in it is formatted.

The decimal and thousands signs, short dates and the point in `mm.` follow the settings of the PC in Visio, not the
language of the text or of the drawing. The renderer writes them the US way, or for the `locale` it is given. A shape without a value of its
own keeps the text that Visio saved, and so does one with its own text, as long as the number in it is the same.

All of this is in `value-format.ts`, whose `formatVisioValue` writes a value with its unit and format like Visio's
`Application.FormatResult`. Text fields and the functions FORMAT and FORMATEX use it. Which pictures an edit accepts is
decided where the edit is.

`own-field-value-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. It has one
stencil shape with the text `3000 mm` and fifteen instances of it. Only output was measured; no Visio binary was inspected.
