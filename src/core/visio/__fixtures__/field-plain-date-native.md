# Dates saved as plain numbers

How Visio 16.0 (build 20625) shows a date field whose value is a plain number.

- Timelines and milestones keep a date as the number of days since 30 December 1899, with the time as the fraction. The
  `Value` cell has no unit `DATE`; only the picture in `Format`, such as `{{d-MMM-yy}}`, says that it is a date.
- An instance without a text of its own has only the new `Value` and `Format`. The `<fld>` text it inherits is the one of
  the stencil shape, here 11/16/2009, and Visio never shows it.
- The time is rounded to the second. `am/pm` in the picture is written in capitals.
- Numbers below 0, or from 2958465 (31 December 9999) on, show nothing.
- Just before midnight Visio keeps the old day and writes `24:00:00`, or `12:00 PM`. This is not copied: the renderer
  shows midnight of the next day.

![Visio 16, the renderer before the fix and after it](field-plain-date-native.png)

`field-plain-date-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. It has one
stencil shape and five instances of it with other dates and pictures. Only output was measured; no Visio binary was
inspected.
