---
title: Fill in a form from a macro
product: vba
date: 2026-12-15
---

After you enable macros, a VBA macro can open a saved UserForm with labels,
text boxes, check boxes and command buttons. You can type into the form and
use its buttons to update the open document. Press Escape to hide it.

![An Excel macro showing a contact form with a name, a Ready check box and a Save button](../assets/vba-user-form.webp)

The editor reads simple layouts and supports both modal and modeless forms.
A form can update related fields when a macro changes a text box or check box.
For example, a `NameBox_Change` handler can refresh a greeting as the form opens.
See [UserForm support and limits](../../../shared/vba.md#userforms).
