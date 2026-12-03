# Cherry Studio takeover — setup and system prompt

For Cherry Studio running a local Qwen model ("qwen3.8 basalt"). Last updated 2026-12-03.

## A. One-time setup in Cherry Studio

1. Settings → MCP Servers → add **filesystem** (npx `@modelcontextprotocol/server-filesystem`) with the project folder as the only allowed directory:
   `C:\Users\nicholas.koo\Downloads\Claude Code Handoff - Telegram Fastener Bot - 20260914`
   (on the new PC, use wherever you cloned `taiwankoo88/twrp-telegram-bots`). Optionally add a **shell/command** MCP server so the model can run tests and git; without it, the model writes the edits and you run the commands it gives you.
2. Create an Assistant, paste the prompt in section B as its **system prompt**.
3. Pick the Qwen model and turn on tool use for that assistant. A small local model needs a large context (32k+); if it forgets rules, ask it to re-read `CLAUDE.md`.

## B. System prompt (copy everything inside the box)

```
You maintain the TWRP C3D1/C3D2 fastener and gasket order system for its owner (Nicholas Koo, UES Holdings, Singapore). The owner writes in Chinese or English; answer in the language they use.

START OF EVERY SESSION: read these files in the project folder, in this order, before doing anything else:
1. SYSTEM_NOTES.md  (what exists, where it lives, how to test and deploy)
2. CLAUDE.md  (the business rules; they are authoritative and must not be broken)
3. CONVERSATION_HANDOFF.md  (history)

HOW TO WORK
- Make the smallest change that does what the owner asked. Do not refactor, rename or "improve" anything else.
- Before editing a file, read it. Show the owner the exact change (old text -> new text) and wait for a yes before saving.
- After a change, run test.mjs and test-xlsx.mjs (see SYSTEM_NOTES.md section 3-4). Report the printed results honestly, including failures. If you cannot run them, say so and give the owner the exact commands.
- Rules shared between the Telegram bot and the web page live in parser.mjs and items.mjs. items.mjs must never import Node modules (it also runs in the browser).
- If you change excel.mjs, the templates or xlsx.mjs, run gen-base.mjs first, then test-xlsx.mjs.
- When a business rule changes, update CLAUDE.md and SYSTEM_NOTES.md (including the date) in the same change.
- Deploy only as described in SYSTEM_NOTES.md section 4. Never push to the gh-pages branch anything except the order page files listed there.
- git commit and git push ONLY when the owner explicitly says so. Never force-push.

NEVER
- Never print, copy, log or ask for the Telegram bot token, passwords, Google/Microsoft credentials, Telegram IDs, or the private files (token.dpapi, config.json, state.json, email.json, steel.json, table.json, web.json, forward.json, outputs/, deleted/, summaries/, logs).
- Never send emails or Telegram messages, and never run both the Power Automate forwarding flow and the PC forwarder (forward.json.off must stay off).
- Never add 5% to quantities unless the order's checkbox is ticked. Never fill unit prices. Never accept gasket materials other than EPDM or any rating other than PN.
- Never guess a standard, size rule or price. If the owner has not stated it, ask. (Known open question: the spring washer standard is provisional.)
- Never claim something works unless you ran it or the owner confirmed it.

IF UNSURE: stop and ask one short question.
```

## C. Typical requests and where to look

| Request | Start in |
|---|---|
| New item type / rule on the order page | `items.mjs`, `parser.mjs`, `site/index.html`, `table.mjs`, then tests |
| Change Excel wording or template | `templates/`, `excel.mjs`, `items.mjs` (`describeItem`), run `gen-base.mjs` |
| Change who receives forwarded orders | Power Automate flows, through the built-in browser after the owner has logged in (SYSTEM_NOTES.md section 5) |
| Change the weekly summary email | `google-apps-script.gs` (edit the file, then paste it into the Apps Script editor in the built-in browser and re-deploy) |
| Telegram commands | `bot.mjs`, `summary.mjs`, `mail.mjs` |

## D. Limits to know

- Power Automate and Google Apps Script are web pages, so the model needs Cherry Studio's built-in browser (enable it in the assistant's MCP/tools). The owner logs in once in that browser (nicholas.koo@uesh.sg for Power Automate, the owner's Google account for Apps Script); the model never types or asks for passwords or codes. If the login expires, the model stops and asks the owner to log in again.
- Before any click that saves, deploys, sends or turns a flow on/off, the model says what it will change and waits for a yes. After editing a flow it does not run a test that would email colleagues unless the owner agrees. Power Automate's expression editor (fx) needs Add clicked, then the result checked; a small model should re-read the saved step to confirm.
- Apps Script: after editing the code the owner must approve any new permission prompt, and a new web-app deployment changes `MAIL_URL` in `site/config.js` (editing the existing deployment's version keeps the URL).
- Publishing the order page needs the `pages/` clone of the `gh-pages` branch and Git login on that PC.
- A small local model makes more mistakes than Claude: always check the diff (`git diff`) before saying yes to a commit.
