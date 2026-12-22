---
title: Choose, scroll and step in a macro's form
product: vba
date: 2026-12-22
---

Forms opened by a VBA macro can now hold option buttons, toggle buttons, list boxes, combo boxes,
spin buttons and scroll bars. A macro can fill a list with `AddItem` or `List`, read the choice
from `Value` or `ListIndex`, and respond as you choose, drag or type.

You can use the whole form from the keyboard: Tab follows the form's own order, the arrow keys
choose within an option group, and Enter and Escape press its Default and Cancel buttons. Typing
finds a row in a list, also in one where several rows can be chosen, and a macro can call the form's
`UserForm_Initialize` again to refill it. Frames
and multicolumn lists are not supported yet. See
[form controls](../../../shared/vba.md#form-controls).
