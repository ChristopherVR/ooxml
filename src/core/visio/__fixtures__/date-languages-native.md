# Dates in the language of their text

Visio 16.0 (build 20625) writes the month and the day of a date in the language of the text it stands in (`Char.LangID`).

![Visio 16 and the renderer before and after the fix](date-languages-native.png)

- The month next to a day has its second form in Russian and Polish (`июля`, `lipca`).
- Text in quotes is part of the picture: `{{d MMMM yyyy 'г.'}}`.
- The six fields have the formula `DATETIME(41467)`. The text saved in the file is the English one from before the language was
  set, so it cannot be used.

Before, the renderer wrote the names in English or kept the saved text.

`date-languages-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. Only output was
measured; no Visio binary was inspected.
