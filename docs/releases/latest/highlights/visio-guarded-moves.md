---
title: Visio shapes can move along their free axis
product: visio
date: 2026-12-30
---

Some custom Visio shapes use a formula to hold their horizontal or vertical position.
If `GUARD` protects a direct `SETATREF` formula or the constant User value it names,
dragging diagonally now moves the shape along its free axis. The protected formula
stays in place, and glued connectors follow the shape.
