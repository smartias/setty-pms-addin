# Setty PMS — Outlook Add-in

## Files
- `manifest.xml` — Outlook add-in manifest (upload this to deploy)
- `taskpane.html` — task pane UI
- `taskpane.js` — all logic (auth, Supabase, Graph API)
- `commands.html` — required stub

## Setup Steps

### 1. Create GitHub Repo
1. Create a new repo at github.com: **smartias/setty-pms-addin** (must be exactly this name)
2. Upload all four files to the repo root
3. Go to Settings → Pages → Source: Deploy from branch → Branch: main → / (root)
4. Wait ~2 minutes for GitHub Pages to activate
5. Verify: visit `https://smartias.github.io/setty-pms-addin/taskpane.html` — you should see the sign-in screen

### 2. Create icon files
You need four icon PNG files in an `/assets/` folder in the repo:
- `icon-16.png` (16×16)
- `icon-32.png` (32×32)
- `icon-64.png` (64×64)
- `icon-80.png` (80×80)
- `icon-128.png` (128×128)

These can be simple SETTY logo PNGs. The add-in will work without them but Outlook may show a default icon.

### 3. Azure App Registration — Add Redirect URI
1. Go to: portal.azure.com → Azure Active Directory → App registrations
2. Find app with Client ID: **c4739c11-e89b-4a04-9580-f2d886356301**
3. Click Authentication → Add a platform → Single-page application
4. Redirect URI: `https://smartias.github.io/setty-pms-addin/taskpane.html`
5. Click Configure, then Save

### 4. Deploy the Manifest to Outlook
**Option A — Admin deployment (recommended, deploys to whole team):**
1. Go to Microsoft 365 Admin Center (admin.microsoft.com)
2. Settings → Integrated apps → Upload custom apps
3. Upload `manifest.xml`
4. Assign to: All users (or specific users/groups)
5. Takes ~24 hours to propagate to everyone

**Option B — Individual sideload (for testing):**
1. In Outlook desktop: File → Manage Add-ins → "My add-ins" → Add a custom add-in → Add from file
2. Select `manifest.xml`
3. Appears immediately in your Outlook only

---

## How It Works

**New opportunity (More actions):** for a request that is not in the PMS yet and
came in one email. "New opportunity from this email" opens a short form (name
from the subject, sender's firm from the directory) and one button that runs in
order: create the pipeline record (`newOpportunityRecord`, marked
`createdVia: "outlook"`; the PMS fills its phase schedule on load), create the
Proposals folder, save the email, file its attachments. A failed step is named
and does not undo the earlier ones. The last step is a button that opens Claude
to read the request (`newOpportunity.test.mjs`).

**Proposals (pipeline projects):** once the request email is saved to a project that
is not awarded yet, the pane shows "Have Claude set up the proposal". It opens
Claude with a prompt that reads the email and the project's Proposals folder
through the Setty PMS connector and stages the facts with `save_proposal_intake`;
the person ticks and applies them in the PMS (Proposal section, "Set up from the
request"). A pipeline project has no project folder, so a hand "Save to Project"
there also puts the email's attachments into the project's proposal folder
(`project.proposalFolderUrl`, in the Proposals library) so Claude can read the
RFP. The row shows what is still missing and has a "File N attachments" button
for emails saved earlier or logged automatically. A file already in the folder
is never replaced, signature pictures are skipped, and a refused upload is named
(`proposalIntakeButton.test.mjs`).

**File descriptions:** an attachment the pane files in SharePoint (an awarded
project's email folder, or a pipeline project's proposal folder) gets its
built-in Description set: the email's subject, sender and date, the project and
who filed it (`attachmentDescription`, `attachmentDescription.test.mjs`). A file
that was already there is not touched. A refusal never fails the save: the
proposal row names it, and an email save records it in `pms_addin_telemetry`
(operation `attachment-descriptions`). The email folder's `_pms-metadata.json`
also carries the email's subject, sender and date.

**Saved-email card (awarded projects):** once an email with attachments is saved
to SharePoint, the "✓ Saved" card carries "Have Claude read the attachments". It opens
Claude to read the files filed with the open email and say what each one is,
what it asks of Setty and what needs action, then save that read as one file
beside them, "Claude read - <date>.md", through the connector's
`upload_document` (never over a file). Nothing else is written, and nothing in
the PMS (`askClaudeAttachments.test.mjs`). The card then shows
"Claude's read is saved <date>: open it" once such a file is in the email's
folder: it looks when drawn and when the pane gets focus back
(`claudeReadOnCard.test.mjs`).

Open any email in Outlook. Click **Setty PMS** in the ribbon.

The task pane opens on the right with:
1. The email subject and from/date shown at top
2. A project search box — type to search by name or project number
3. Once a project is selected:
   - **📁 Save to SharePoint + Project Record** — uploads email as HTML to `/Emails/YYYY_MM_DD Subject/` and saves to the project's Emails tab in PMS
   - **📝 Log as Note** — pre-fills subject as note body, pick category (Meeting, Site Visit, Client Communication, etc.), saves to Notes tab
   - **🔵 Log as RFI** — pre-fills title from subject and From as contractor; the number is the project's next (highest ever used + 1, the same rule as the PMS) and the due date comes from the project's RFI review period (default 5 business days). Discipline is required because it sets the SharePoint folder. A Procore / Forma / Newforma / Kahua notification is recognised on the main view and offered as "Log as RFI with these details", prefilled from the email and saved with the portal's own number and vendor so the Tracker and the PMS treat it as the same item.
   - **📋 Log as Submittal** — same pattern; the due date comes from the project's submittal review period (default 10 business days). On Log Review, the stamp sets the status (Revise and Resubmit / Rejected → Resubmittal Required).
   - **👤 Extract Contact** — parses the email signature for name, title, company, email, phone; lets you save to the Client Directory or project POC list

---

## Known Limitations
- The add-in reads emails from your mailbox only (not shared mailboxes) unless you have delegate access
- Contact extraction uses heuristic parsing — works well for standard email signatures but may need manual cleanup for unusual formats
- Admin deployment requires M365 Global Admin or Exchange Admin role

- **Pipeline projects show their prime.** In the project picker, the suggestions and the selected badge, a pipeline project shows "with <prime>" in the small line where an awarded project shows its number (`projectSmallLabel`, `pipelinePrimeLabel.test.mjs`): one job can be pursued with several primes, each its own PMS record. Awarded projects are unchanged. The "SharePoint folder not set up for this project yet" hint shows on awarded projects only (`spFolderHintWanted`): a pursuit gets its folder at award.

- **Claude's read is filed by the pane.** The chat saves its read with the connector's `save_email_read` (table `pms_email_reads`); the connector cannot write to SharePoint. When the saved-email card is drawn, and when the pane gets focus back, `fileSavedClaudeReads` writes each unfiled read into the email's folder as "Claude read - <date>.md" (`claudeReadFileName`, never over a file) and marks the row filed. A read that cannot be filed shows on the card with "Try again". The prompt also has Claude name review comments and cost estimates among the attachments and ask before logging them (QA log, cost estimate review).
