---
title: LAMBDA recursion reaches Excel's depth
product: excel
date: 2026-12-17
---

A recursive LAMBDA, such as `=LET(f,LAMBDA(f,n,IF(n=0,0,1+f(f,n-1))),f(f,4000))`, now calculates
to the same depth as Excel (4,095 nested calls) instead of stopping with `#NUM!` at about 700
levels, because deep LAMBDA calls no longer use the browser's call stack.

XIRR also follows Excel more closely: a union of ranges is `#VALUE!`, and a schedule that starts
with a zero or blank cash flow gives the result Excel gives.
