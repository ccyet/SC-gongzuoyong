---
name: shell-doc-cli-hygiene
description: Use when Codex needs to call shell commands or CLIs that pass URLs, Chinese text, Markdown/XML/HTML document content, large payloads, or Lark/Feishu docs/sheets/mail commands. Prevents common failures with shell quoting, zsh globbing, missing PATH tools, argument-length/log leakage, API version flag differences, rich-cell encoding, and document-format mistakes. Especially use before creating/updating Feishu documents or spreadsheets, generating mail drafts, or splitting files for permission isolation.
---

# Shell And Document CLI Hygiene

## Fast Checklist

Before executing fragile CLI work:

1. Run the tool's `-h` for the exact subcommand on first use in the turn. Do not trust memory for flag names.
2. Quote URLs and shell metacharacters. In `zsh`, an unquoted URL with `?` can fail as glob syntax.
3. Prefer argument arrays through Node/Python `execFileSync`/`subprocess.run` when commands need many dynamic values.
4. Do not pass large Markdown/XML/HTML payloads directly as shell command arguments. Use `@file`, stdin, or a small script that passes an argv array.
5. Keep write operations explicit and then read back the created/updated object to verify.
6. If the user requires information isolation, create separate files/documents. Separate sheets/tabs in one spreadsheet are not isolated.

## Shell Rules

- Use `rg`/`rg --files` for searching.
- Use `multi_tool_use.parallel` for independent reads.
- Avoid noisy shell chains for exploration. Separate commands are easier to review and debug.
- Quote every URL: `'https://...?...'`.
- Quote paths containing Chinese, spaces, or OneDrive components.
- If `npm`, `npx`, or a CLI is missing from `PATH`, check bundled runtime paths and known workspace config before installing or assuming failure.
- Do not use shell string concatenation for untrusted input. Build argv arrays in Node/Python for dynamic command calls.
- Avoid printing secrets or full access tokens. Also avoid dumping full email/document bodies in error messages.

When a command contains large user-facing content, prefer this pattern:

```js
const { execFileSync } = require("child_process");
execFileSync(node, [cli, "docs", "+create", "--content", content, "--as", "user"], {
  env,
  encoding: "utf8",
  maxBuffer: 1024 * 1024
});
```

If the payload is very large or likely to appear in stack traces, write a temporary payload file in a writable workspace/tmp path and pass the CLI's `@file` or stdin form when supported.

## Feishu/Lark CLI Rules

- Always read the relevant `lark-*` skill plus `lark-shared` when the task triggers a Lark skill.
- Use `--as user` for user-owned cloud docs, sheets, mail, calendar, and drive resources unless there is a clear app/bot requirement.
- If auth fails with a missing scope, follow the returned `auth login --scope ...` hint. If it says the app is pending approval, stop trying that feature and use a safe artifact fallback.
- For sheets, call `sheets +info` first to get spreadsheet token, sheet IDs, sheet titles, row counts, and freeze status.
- For docs, run `docs +create -h`, `docs +update -h`, or `docs +fetch -h` for the exact API version before using flags.
- After writes, verify with `+info`, `+read`, `+fetch --scope outline`, or the relevant get/list command.

Common flag differences seen in practice:

- `docs +create --api-version v2` uses `--content` and `--doc-format markdown|xml`, not `--markdown`.
- `docs +update` commonly uses `--markdown`; `overwrite` is destructive and should be intentional.
- `docs +fetch` uses `--doc`, not `--url`.
- `sheets +create` returns a spreadsheet token/url, then `sheets +info` is needed to get the first sheet ID.

## Document Content Rules

- Keep generated document content out of shell interpolation. Markdown tables, XML tags, backticks, links, and Chinese punctuation are easy to break in command strings.
- Do not duplicate the document title as the first Markdown heading when the CLI has a title parameter.
- Lark-flavored Markdown supports XML-like tags. Do not escape tags like `<callout>` or `<whiteboard>` when they are meant to become document blocks.
- Use fenced code blocks for email bodies only when the user wants copyable raw text. Use normal Markdown sections when the content should be editable prose.
- URLs written into Sheets may read back as rich objects/arrays, not plain strings. Normalize these when verifying data.

## Spreadsheet Formatting Rules

When formatting generated Feishu sheets:

- Freeze key rows/columns after creating or writing.
- Set column widths and row heights explicitly when relying on wrapping or long Chinese text.
- Set table headers bold, horizontal center, vertical center, and use embedded `\n` line breaks in header labels when automatic wrap cannot be directly controlled.
- For currency/amount columns, set number format and verify with `FormattedValue`.
- Hide unused trailing columns only after confirming no data will be needed there.
- If the user says recipients must not see each other's data, create separate spreadsheet files and send only each recipient's file link.

## Mail Draft Rules

- Never send email without explicit user confirmation.
- Creating drafts is safer than sending, but still requires mailbox write permission.
- If mailbox authorization is unavailable, create a Feishu doc or sheet containing subject/body drafts and mark recipients as `待补充`.
- For per-recipient confidential sends, use only that recipient's isolated document/sheet link in the email body.

## Validation Pattern

For Feishu document/spreadsheet work, finish with:

- created/updated object URL(s)
- read-back proof: outline, rows, title, freeze state, or formatted values
- explicit note if a requested operation could not be done because of auth, permission, or sandbox limits
