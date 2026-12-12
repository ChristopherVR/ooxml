---
title: Inspect a running VBA project's state
product: suite
date: 2026-12-13
---

After enabling macros and running a procedure, use the Immediate window to inspect
a public variable such as `Public Count As Long`. Enter `?Count` to see its current
value or `Count = 0` to set it. Direct public procedure calls with simple literal
arguments can also reuse the running project's state. Compound expressions and
multiple statements still run in a fresh copy.
