# Visio

For an existing drawing, read `visio_inspect` and match the page id, shape id, layer, surrounding shapes and connectors. Shape identifiers belong to a page. Distinguish background elements from foreground ones.

For a new linear process use `visio_create` with 2 to 12 short steps in order. The file has a native shape for each step and a connector glued to each successive pair. A sequence cannot express branching. If a workflow depends on decisions or loops, explain this limit and preserve the branches in the plan.

```json
{
	"name": "visio_create",
	"arguments": {
		"filePath": "orders.vsdx",
		"steps": ["Receive order", "Check stock", "Ship order"]
	}
}
```

```json
{
	"name": "visio_inspect",
	"arguments": { "filePath": "orders.vsdx" }
}
```

Use `visio_edit` for one atomic batch of supported changes. Prefer replace-plain-text for a simple label. Movement and sizing use inches with the origin at the lower left. If the source cannot support a requested operation, report the limitation without substituting a destructive approximation.

Reopen the saved drawing with `visio_inspect`. Check text, dimensions, connector endpoints and diagnostics. Inspect routing visually in the editor if available. A valid edit alone does not establish routing or rendering fidelity.
