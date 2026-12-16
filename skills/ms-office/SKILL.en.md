---
name: ms-office
description: Drive the Office desktop documents the user has open (Word / Excel / PowerPoint) via a local bridge: read, write, edit, format, polish, restructure, charts, comments, changes visible live. On Windows, for any Word / Excel / PowerPoint request — including “edit my open blank Word”, “edit my open Word”, or polished, refined, premium, enterprise-grade or solemn styling — load this skill first; it checks whether the doc is open. Do not load the built-in office skill or file tools. No files on disk.
whenToUse: The user asks to read, write, edit, create, format or improve a Word / Excel / PowerPoint document (including “my currently open blank document”, “edit in my open Word”, or requests for polished, refined, premium, enterprise-grade, business, formal or solemn styling), and Microsoft Office desktop is installed. Whether the document is open is checked inside this skill, not used as a trigger condition; if not open, have the user open it and continue. On Windows, always select this skill first instead of the built-in office skill or file-level tools.
---

# MS Office (DSH ↔ Microsoft Office)

## Priority

On Windows with Microsoft Office desktop installed, read, write, generation, formatting and improvement of Word / Excel / PowerPoint documents go through this skill first. Changes happen in the open document window, so the user sees the work and can intervene at any point.

If the document is not open, have the user open it in Office, or create and open a blank document, then continue with this skill. Do not switch to a file-level tool for that reason.

Other platforms do not meet the precondition; state the reason and let the user choose how to proceed.

File-level tools are not a fallback for this skill. They edit files on disk; the document the user has open does not change, and unsaved edits may be overwritten.

DSH's built-in `office` skill (python-docx / python-pptx / openpyxl and the `document_render` / `document_convert` / `document_recalculate` tools) only handles files on disk; it is neither a prerequisite nor a substitute for this skill. Even when the user only says “edit my currently open blank Word document” or “edit in my open Word”, or the built-in `office` skill has already been loaded in the session, read `/office/status` for this skill first; do not look for a disk path first and do not call the built-in `office` skill or `document_*` tools first. A blank or unsaved document has no disk path and can only be handled through this skill.

### Rule out recoverable conditions first

The following are not plugin failures. Ask the user to restore the condition and continue:

- Announcement file missing or bridge not running: have the user start the service in plugin settings.
- `addin_offline`, target offline, or a manifest not reloaded after a port change: have the user open the pane, open the document, or close and reopen it.
- Rejected arguments, enum values, style names or paragraph indexes: correct them from `/office/capabilities` and the error's actual list, then resend.
- `timeout`, `execution_unknown`, `verificationWarnings`: query the original command and read the document back before deciding.
- `rejected`: the user declined the change in the pane. The task ends here; do not resend and do not bypass that decision with another tool.

### After the plugin is confirmed unusable

Only these conditions count as the plugin being unable to complete the task:

- The capability list has no action for it, or the runtime interface requirement is not met.
- The bridge repeatedly fails to start, or the pane and instance stay offline.
- The same action keeps failing after arguments were corrected from the live list.
- The precondition is absent: no Office desktop, WPS or web Office only, or the document cannot be opened in Office.

Stop writing. Tell the user where it stopped and what was already tried, then offer two options and wait for an explicit choice:

1. Fix the plugin and continue. State which action or interface level is missing; extend the capability after the user agrees, then finish through the plugin.
2. Use an external tool. State the cost: it edits a file on disk, the open document does not sync, and the work and approval are not visible.

Until the user chooses, do not change plugin code, do not start an external tool, and do not leave a generated file behind. If the user explicitly chooses an external tool, follow that choice.

## Scope

- It only reaches Microsoft Office **desktop** documents the user **already has open** (not WPS, not Office on the web).
- Execution happens in the **add-in task pane inside the document**, so the pane must stay open; closing it yields `addin_offline`.
- **There is no "open a file" capability** — if the file is not open in Office, this skill cannot touch it.

## 1. Get the bridge address first

It defaults to `http://127.0.0.1:3000`, but **the port is configurable and the service picks another one when
it is taken** — so do not assume 3000. The live address is written by the bridge itself into a small
announcement file. **Read it; do not guess:**

```
$DSH_HOME/dsh-ms-office/bridge.json      # ~/.dsh when $DSH_HOME is unset
```

```json
{ "plugin": "dsh-ms-office", "url": "http://127.0.0.1:3000", "port": 3000, "pid": 1234 }
```

Take the `url` field and append the paths below to it. Every `/office/...` path is relative to that address.

- **File missing** → the bridge is not running. Ask the user to confirm it reads "running" in the plugin
  settings, and **do not retry in a loop**.
- If the port differs from what you used before, **trust the file** (the user may have changed it).

## 2. Confirm the target document is online

`GET /office/status` → `instances: [{ instanceId, host, docUrl, docTitle, online, lastBeat }]`

- **Identify the document by `docUrl`**; when it is empty (unsaved document) fall back to `docTitle`.
- If several instances could be the target, **ask the user which one** — do not guess.
- Target offline → ask the user to open the document and enable the "DSH Office Runner" pane under
  **Home / Developer → Add-ins → Developer Add-ins**. **Do not retry in a loop.**
- If the user just changed the port, the manifest URL has followed, but Office only reads that manifest when a
  document loads — ask the user to **close and reopen** the document.

## 3. Look up capabilities

`GET /office/capabilities?lang=<zh|en>` → `actions: [{ name, hosts, destructive, requirement, args, returns? }]`

- `hosts` = the applications that can run the action; `destructive: true` = an overwriting action (see step 5).
- `args` documents inputs; `returns` documents action data within the single response `result` object. Read `response.result.tables`, not `response.tables` or `response.result.result.tables`.
- Enum values are case-insensitive (`align:"left"` passes as well); when one is rejected the error lists the
  valid values — fix it from the list instead of guessing.
- Field names follow `args`. `kind`→`type`, `width`/`height`→`w`/`h`, `fontSize`→`size` are accepted aliases;
  colors accept `#RRGGBB` only.
- `shapeType` values are Office's, not ours: the plugin does not guess the enum, so any PascalCase name is
  accepted, and when execution fails the error appends the list of values verified against the add-in — fix
  it from that list instead of guessing.
- **Never quote a fixed action count back to the user** — use what this call returns.
- Omit `lang` to let the server infer it; pass the user's language explicitly for anything the user will read.

## 4. Send the command

`POST /office/command`:

```json
{ "action": "read_selection", "instance": "<instanceId>", "args": {} }
```

- **`instance` is required.** With several documents open, omitting it can land the command on the wrong
  document — this is a hard rejection, not a warning.
- It waits for the final result, up to 180s by default (`timeout`); set the calling script's HTTP timeout slightly longer.
- Commands are serialized per instance; different instances execute independently. For writes, supply a top-level `idempotencyKey` (non-empty string, at most 128 characters). The same instance, key and arguments reuse the original command or result; changed arguments are rejected.
- Returns `{ ok, commandId, host, instance, result }`, or `{ ok: false, code, error, result? }` on failure.
- **Serialize the request once with sufficient JSON depth and send UTF-8 bytes.** Objects and arrays are not strings; do not serialize `$json` again or wrap a string parameter in `{value:...}`. Prefer `Invoke-RestMethod` in noninteractive PowerShell.

```powershell
# Set $bridgeUrl, $instanceId and $styleName from live discovery and actual style reads.
$payload = @{ action = 'word_read_styles'; instance = $instanceId; args = @{ names = @($styleName) } }
$json = $payload | ConvertTo-Json -Depth 8
$bytes = [Text.Encoding]::UTF8.GetBytes($json)
$response = Invoke-RestMethod -Uri "$bridgeUrl/office/command" -Method Post -Body $bytes -ContentType 'application/json; charset=utf-8' -TimeoutSec 200
if (-not $response.ok) { throw "$($response.code): $($response.error)" }
$data = $response.result
```

Use the same serialization for nested targets/font patches. Correct malformed UTF-8 before resending a `bad_encoding` request; do not resend the same bytes.

## 5. Handle the result

This section covers each return code. On a blocked flow, apply the Priority section above; the tool path does not change.

- In `ask` mode the pane shows a preview and waits for user approval; keep waiting on the original request rather than resending. Approval lasts at most 120 seconds and cannot exceed `expiresAt`; a failed preview prevents execution.
- External `args.confirm` is ignored. Internal approval invokes a single-use closure bound to `commandId`, without a `confirm` argument. Do not resend approval arguments when seeing `confirm_required`.
- `timeout`: query `GET /office/commands/:id` first. It returns top-level `commandId`, `status`, `expiresAt` and `response`; states are `pending` / `executing` / `completed` / `expired` / `execution_unknown`. `response` may be a timeout response and does not prove a write never happened.
- `execution_unknown` keeps the instance occupied until a late result arrives; do not blindly resend writes. Query the original command and inspect the document. History holds at most 1000 commands, completed entries last at most one hour, and records do not survive a restart. `/office/status` exposes `pendingCommands` and retains legacy `pending`.
- `rejected`: the user declined, or approval timed out. Stop, respect the decision, **do not resend**.
- `addin_offline`: the pane is not open. Tell the user, **do not retry**.
- `bad_encoding`: the body was not valid UTF-8 (usually a script sent non-ASCII text in the local codepage).
  Resend it as UTF-8 — **do not resend the same bytes**.
- "Nothing found" is not an error: `search` / `replace_all(dryRun)` return `ok:true + count:0`. Report that faithfully.
- Verify against the `previousState` / `afterState` / `document` fields actually returned; fields may be absent or truncated. Do not assume complete document readback on every write. `verificationWarnings` means verification was incomplete; `ok:true` still reports a successful write.
- Excel `read_range` / `read_document` load at most 5000 cells; read large sheets in separate regions. `apply_filter.column` is 1-based. Values filters accept `criteria:{values:["a"]}` or shorthand `criteria:["a"]`; Custom uses condition objects such as `criteria:{criterion1:">2"}`. Check capabilities for the filter-mode argument.
- `POST /office/commands/:id/start` and `/office/result` are pane-only; callers must not claim execution or submit results themselves.

Full error codes and what to do about each (including whether it is retryable): `GET /office/errors?lang=<zh|en>`.

## 6. Assess formatting after every edit

Before reporting an editing round complete, **assess whether the affected region needs formatting improvements**, including content-only requests and deadline pressure. Read actual content and nearby styles; consider purpose, heading hierarchy, lists/tables, spacing, alignment, readability and layout. Expand the assessment only when the edit has a wider effect.

Explicit constraints, locked templates and established reasonable styles take priority. A typo correction with healthy formatting needs no beautification. Where added content introduces actual hierarchy, consistency or layout problems, load `office-document-styles` and make justified local improvements within existing authorization. Do not reset whole-document fonts, themes or global styles as a default; clarify changes that exceed scope or conflict with constraints.

When the user asks for “polished”, “refined”, “premium”, “enterprise-grade”, “business”, “formal” or “solemn” visual quality and the Word document is blank or has no refined styling (only default Normal or scattered direct bold/font-size tweaks, with no heading hierarchy or custom styles), load `office-document-styles` directly and apply the plugin's bundled Word base style system to the whole document first (范本正文 / Title / Heading1-3 / Caption global styles, consistent fonts, first-line indent, line spacing, tables, header and footer). Do not settle for scattered bold, font-size or color tweaks, and do not invent a separate style. Word defaults to a black-and-white/gray palette with solemnity first: headings, body text, tables and captions use black #000000 (neutral gray only for de-emphasis); hierarchy comes from font family, size, weight, spacing and rules, not color. Unless the user explicitly specifies a brand color or asks for color, do not color headings, quotations or emphasized sentences in green, blue, brown, gold or red; when applying built-in heading styles, set the color explicitly to black so it does not inherit Word's theme blue. Only when reasonable styles or a locked template already exist should you limit changes to the affected region.

Read back changed content/styles and inspect relevant native output when available. Report the formatting decision, actual corrections and evidence briefly. Without visual evidence, do not claim pagination or overflow was verified.

## Security contract

- The bridge only accepts requests from its own local origin: a mismatched `Origin`, or a `Host` that does not
  match, is rejected with 403.
- Overwriting writes go through pane approval by default (`confirmMode=ask`); the user can switch the pane to auto.
- Leave approval to the user in the pane; external approval parameters grant no execution rights.
- Only touch documents the user has open locally and whose pane is online.
