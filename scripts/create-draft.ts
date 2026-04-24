/**
 * One-off: open an HTML draft in Outlook. Uses the same flow as index.ts draftEmail.
 * Usage: bun run scripts/create-draft.ts
 */
import { runAppleScript } from "run-applescript";
import * as fs from "fs";
import * as path from "path";

const TO = process.env.DRAFT_TO ?? "jim.frantzen@gmail.com";
const SUBJECT = process.env.DRAFT_SUBJECT ?? "Weekly status summary";

const HTML = `<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin:0; padding:0; background-color:#f4f4f7; font-family:Arial, Helvetica, sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background-color:#f4f4f7; padding:40px 0;">
    <tr><td align="center">
      <table width="600" cellpadding="0" cellspacing="0" style="background-color:#ffffff; border:1px solid #e5e7eb; border-radius:8px; overflow:hidden;">
        <tr><td style="background-color:#1e3a5f; padding:24px 32px;">
          <p style="margin:0 0 4px; color:#93c5fd; font-size:12px; letter-spacing:0.04em; text-transform:uppercase;">Status update</p>
          <h1 style="margin:0; color:#ffffff; font-size:20px; font-weight:600;">Weekly status summary</h1>
        </td></tr>
        <tr><td style="padding:32px;">
          <p style="margin:0 0 20px; color:#111827; font-size:16px; line-height:1.6;">Hi team,</p>
          <p style="margin:0 0 24px; color:#374151; font-size:15px; line-height:1.65;">Here is a concise snapshot of where things stand this week. Please reply with corrections or anything I missed.</p>
          <p style="margin:0 0 8px; color:#111827; font-size:14px; font-weight:600;">Highlights</p>
          <ul style="margin:0 0 20px; padding-left:20px; color:#374151; font-size:14px; line-height:1.65;">
            <li>Shipped the agreed milestone on schedule.</li>
            <li>No production incidents tied to our changes.</li>
            <li>Stakeholder review completed; feedback incorporated into the backlog.</li>
          </ul>
          <p style="margin:0 0 8px; color:#111827; font-size:14px; font-weight:600;">This week</p>
          <ul style="margin:0 0 20px; padding-left:20px; color:#374151; font-size:14px; line-height:1.65;">
            <li>Finished integration testing for the next release candidate.</li>
            <li>Documented runbooks for deployment and rollback.</li>
            <li>Aligned with dependent teams on API contract for the upcoming sprint.</li>
          </ul>
          <p style="margin:0 0 8px; color:#111827; font-size:14px; font-weight:600;">Risks and blockers</p>
          <p style="margin:0 0 20px; color:#374151; font-size:14px; line-height:1.65;">None at the moment. I will flag early if vendor turnaround or environment access slips.</p>
          <p style="margin:0 0 8px; color:#111827; font-size:14px; font-weight:600;">Next week</p>
          <ul style="margin:0 0 24px; padding-left:20px; color:#374151; font-size:14px; line-height:1.65;">
            <li>Cut the release candidate after final QA sign-off.</li>
            <li>Schedule the go-live window with operations.</li>
          </ul>
          <p style="margin:0; color:#374151; font-size:15px; line-height:1.65;">Thanks,<br/>[Your name]</p>
        </td></tr>
        <tr><td style="background-color:#f9fafb; padding:16px 32px; border-top:1px solid #e5e7eb;">
          <p style="margin:0; color:#6b7280; font-size:12px;">April 23, 2026 — Replace [Your name] and bullets with your project specifics before sending.</p>
        </td></tr>
      </table>
    </td></tr>
  </table>
</body>
</html>`;

function extractName(email: string): string {
  return email
    .split("@")[0]!
    .split(".")
    .map((p) => p.charAt(0).toUpperCase() + p.slice(1))
    .join(" ");
}

async function main() {
  const tmpPath = path.join("/tmp", `outlook_mcp_draft_${Date.now()}.html`);
  const wrapped = HTML.trimStart().startsWith("<html") ? HTML : `<html><body>${HTML}</body></html>`;
  fs.writeFileSync(tmpPath, wrapped, "utf8");
  const escaped = tmpPath.replace(/"/g, '\\"');
  const escapedSubject = SUBJECT.replace(/"/g, '\\"');
  const toName = extractName(TO);

  const script = `
      tell application "Microsoft Outlook"
        try
          set msg to make new outgoing message with properties {subject:"${escapedSubject}"}
          set htmlFile to POSIX file "${escaped}"
          set bodyContent to read htmlFile as «class utf8»
          set content of msg to bodyContent
          tell msg
            make new to recipient with properties {email address:{name:"${toName}", address:"${TO}"}}
          end tell
          open msg
          activate
          return "Draft email opened in Outlook compose window"
        on error errMsg
          return "Error: " & errMsg
        end try
      end tell
    `;

  const result = await runAppleScript(script);
  if (result.startsWith("Error:")) {
    throw new Error(result);
  }
  console.log(result);
  console.log(`To: ${TO}`);
  console.log(`Temp HTML: ${tmpPath}`);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
