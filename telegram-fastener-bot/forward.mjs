// Web orders from the order page arrive in the administrator's Outlook from the Google Apps Script account; they
// are forwarded to procurement through Outlook (ForwardOrders.ps1) every two minutes while the bot runs.
// forward.json (private, not in the repository): {"from", "to", "cc": [...], "body"}; without it nothing happens.
// forward-state.json records when forwarding started and which emails were handled.
import fs from 'node:fs/promises';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';

export function startForwarding(root, notify) {
  const config = path.join(root, 'forward.json');
  const powershell = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  let running = false;
  async function run() {
    if (running || !await fs.access(config).then(() => true, () => false)) return;
    running = true;
    try {
      const {stdout} = await promisify(execFile)(powershell, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', path.join(root, 'ForwardOrders.ps1'),
        '-ConfigFile', config, '-StateFile', path.join(root, 'forward-state.json')], {timeout: 180000, windowsHide: true});
      const result = JSON.parse(stdout.trim().split(/\r?\n/).pop());
      for (const f of result.forwarded || []) {
        console.log(`Web order forwarded to procurement ${new Date().toISOString()}`);
        await notify(`Forwarded to procurement: ${f.subject}${f.requester ? '' : '\n(The order has no requester email, so the requester was not copied.)'}`);
      }
      for (const e of result.errors || []) {
        console.error(`Web order not forwarded ${new Date().toISOString()}`);
        await notify(`A web order could NOT be forwarded to procurement; please forward it yourself.\n${e}`);
      }
    } catch (e) {
      console.error(`Order forwarding failed: ${String(e.message).split(/\r?\n/)[0]} ${new Date().toISOString()}`);
    } finally {
      running = false;
    }
  }
  run();
  return setInterval(run, 120000);
}
