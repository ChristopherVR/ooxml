---
title: Check Diagram runs a drawing's own Visio rules
product: visio
date: 2026-12-19
---

**Process > Check Diagram** now runs the validation rules a drawing carries, such as a company's own
rule set, next to the viewer's generic checks. What they find is saved in the drawing the way Visio
saves it. In the Issues window you can ignore one issue or a whole rule, and Visio shows the same
issues and rules as ignored. **Rules to Check** lists the drawing's rule sets, so you can switch
each one off and on, and **Import Rules From** copies the rule sets of another drawing.

A rule that uses something the viewer cannot work out is listed as not checked, with the reason. It
is never reported as passed. Hosts can run the same check with `checkVisioValidationRules`.
