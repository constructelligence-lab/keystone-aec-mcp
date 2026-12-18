# keystone-aec-mcp

Let Claude Desktop, Cursor or any MCP client read your construction files: IFC models, DXF drawings, Excel workbooks and
PDF specifications. Five ready-made checks cite the page or cell they came from. The server reads only the folder you give
it and makes no network connections.

## Install

With [uv](https://docs.astral.sh/uv/), one line (Claude Code):

```bash
claude mcp add keystone-aec -- uvx --from git+https://github.com/constructelligence-lab/keystone-aec-mcp keystone-aec-mcp --root /path/to/project
```

Claude Desktop or Cursor:

```json
{
  "mcpServers": {
    "keystone-aec": {
      "command": "uvx",
      "args": ["--from", "git+https://github.com/constructelligence-lab/keystone-aec-mcp", "keystone-aec-mcp",
               "--root", "/path/to/project", "--out", "/path/to/reports"]
    }
  }
}
```

Without uv: `pip install git+https://github.com/constructelligence-lab/keystone-aec-mcp`, then run
`keystone-aec-mcp --root /path/to/project`.

## Ready-made checks

| Tool | What you get | Source on each row |
|---|---|---|
| `rfi_log_summary` | Open and overdue RFIs, mean response time (PDF log) | Page and row |
| `submittal_register` | Submittals required by each specification section (PDF) | Page and line |
| `spec_revision_compare` | Clauses added, removed or with changed figures (two PDFs) | Page and quote from both |
| `pay_application_check` | Sum, percentage, balance and retainage errors (G702/G703 style Excel) | Sheet and cell |
| `pay_application_continuity` | Amounts brought forward wrongly, changed scheduled values, missing lines between two periods | Sheet and cell, both files |
| `change_order_check` | Quantity x rate, subtotal and total errors; markup above your cap | Sheet and cell |
| `notice_deadlines` | The date each "within N days" notice clause runs out after an event (not legal advice) | Clause, page and quote |
| `drawing_takeoff` | Lengths, block counts and room areas (DXF) | Layer and name |

With `--out`, a check can also save its rows to a new Excel file in that folder. It never changes your files.

Other tools: list and describe files, query IFC elements, DXF rooms, entities and lengths, sheet rows and formulas,
search a PDF, read a page and check a quote.

## Limits

The checks were tested on generated sample files with known answers, not on a wide range of real project documents.
Layouts vary, so some files will not parse. Check results against the source. This is not engineering, legal or
contractual advice.

## Related

[Keystone AEC models](https://huggingface.co/constructelligence), open-weight models for construction (this server works
with any MCP client and does not need them) · [construction-mcp](https://github.com/constructelligence-lab/construction-mcp) ·
[bim2data](https://github.com/constructelligence-lab/bim2data) · [sheetmeasure](https://github.com/constructelligence-lab/sheetmeasure)

Apache 2.0.
