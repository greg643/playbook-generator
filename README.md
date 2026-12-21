# Greenwich Premier Flag Football Playbook

Greenwich Premier web app for drawing flag football plays or converting a PowerPoint playbook (`.pptx`) into printable coach cards and wristband PDFs.

## Web routes

- `/` — account sign-in and the two-choice Greenwich Premier Flag Football Playbook home
- `/editor` — Playbook Editor for 5v5 and 6v6 plays
- `/pptx-guide` — public PowerPoint (PPTX) Import Guide with non-proprietary deck examples
- `/converter` — signed-in PowerPoint (PPTX) Import screen
- `/reset-password` — notice that email/password recovery has been retired
- `/apple-welcome` — first-time Apple account setup
- `/help` — editor, account, compatibility, and printing help

The PowerPoint (PPTX) Import page verifies the current session before revealing its controls. The upload,
status, and download APIs remain the actual security boundary: they require an authenticated
account, and job results are owner-checked.

## What it produces

- **Offense Coach Card** — 4x4 grid, automatically paginated every 16 plays
- **Defense Coach Card** — Full-page grid of up to 6 defensive formations per page
- **Offense Wristband** — Cut-and-laminate cards, automatically paginated every 8 plays
- **Defense Wristband** — Cut-and-laminate defense reference cards

## Greenwich Premier brand and website address

The website uses **Greenwich Premier Flag Football Playbook**. The GPF logo, self-hosted Barlow
Condensed heading font, and black/lime palette in `dashboard/brand/` match the
app's December 12, 2026 visual system (`brand-gpf.json`, `gpf-header-tile.svg`,
and `barlow-condensed-latin-800.ttf`). The font's SIL license is included.
These are presentation assets only: account IDs, Apple identifiers, storage,
Team API contracts, play drawings, and PDF geometry are not renamed or migrated.

The website address is **https://playbook.greenwichpremierflagfootball.org**.
The existing `https://playbook-generator.pages.dev` host remains available for
native app API requests and in-flight renderer callbacks. Do not redirect its
`/api/*` routes. Greg authorized the production origin switch on December 20.

### Origin switch — December 20, 2026

- The Pages custom domain is active. Greg confirmed the new domain and callback
  are saved in the existing Apple Services ID, `com.greenwichsports.gss.web`.
- Pages `PUBLIC_ORIGIN` and GitHub `PLAYBOOK_PUBLIC_ORIGIN` now both point to
  `https://playbook.greenwichpremierflagfootball.org`. The full Cloudflare
  deployment configuration was compared before and after: no other variables,
  secrets, storage bindings, services, or preview settings changed.
- [Production deployment](https://github.com/greg643/playbook-generator/actions/runs/50723810024)
  successfully redeployed revision `169e712` with the new origin. All 218 web
  tests passed. Live checks confirmed HTTPS/branding, `apple: true`, an Apple
  authorization redirect with the existing Services ID and new callback URL,
  and unauthenticated API denial without redirects on both hosts.
- Real Apple sign-in and saved-book/print/publication acceptance on the new
  hostname still require Greg. Browser-page redirects remain deferred until
  that acceptance; the old host no longer starts Apple sign-in. Cookies are
  hostname-specific, so coaches must sign in again on the new website.
- Rollback: restore both origin variables to `https://playbook-generator.pages.dev`
  and redeploy. Do not rotate keys or migrate account data.

### Cutover progress — December 17, 2026

- Greg authorized deployment and domain setup. Branding revision `b21f00e` is live
  on the existing Pages address (deployment `9534cb07-9e57-48a7-85e3-3138f27a49a4`).
  [CI](https://github.com/greg643/playbook-generator/actions/runs/50226792840)
  and [deployment](https://github.com/greg643/playbook-generator/actions/runs/50226792610)
  passed. The production page serves the new brand and `/api/auth/config` returns
  `apple: true` on the existing host; this is not a new end-to-end Apple login test.
- The new subdomain is registered with the same Pages project, currently **pending**.
  The league zone is active in the same Cloudflare account. The available CLI
  credential cannot access DNS records (HTTP 403); DNS completion requires the
  Cloudflare dashboard or appropriately scoped DNS access.
- Needed DNS: CNAME `playbook` → `playbook-generator.pages.dev`, using the Pages
  custom-domain setup screen. Do not modify the league apex or existing records.
- Apple registration for the new domain/return URL is **not yet verified**.
  `PUBLIC_ORIGIN` and `PLAYBOOK_PUBLIC_ORIGIN` remain on the working Pages origin.
  No browser redirects or native API changes have been applied. Account, auth-state,
  and isolated job buckets are unchanged. Resume steps 1–5 below after DNS and
  Apple setup; do not announce the new address as ready until acceptance passes.

Before moving the website:

1. Add the subdomain to the existing Cloudflare Pages project's **Custom domains**
   and complete DNS/TLS activation. Register it in Pages before adding a CNAME;
   use the existing project and account/job bucket bindings, not a new deployment
   with empty storage.
2. In the existing Apple web Services ID (`com.greenwichsports.gss.web`), add
   `playbook.greenwichpremierflagfootball.org` and the exact return URL
   `https://playbook.greenwichpremierflagfootball.org/api/auth/apple/callback`.
   Retain the old return URL and the existing app association/keys. Do not create
   a different Services ID: coaches must retain the same Apple account mapping.
3. Schedule the cutover: set Pages `PUBLIC_ORIGIN` to the new HTTPS origin (no
   path or trailing slash), deploy, and update the renderer's GitHub Actions
   variable `PLAYBOOK_PUBLIC_ORIGIN` to match. Apple sign-in currently permits
   **one exact origin**; the old hostname will no longer start sign-in after this
   switch. Existing cookies are hostname-specific, so coaches sign in again on
   the new address; their saved books remain in the same account bucket.
4. Verify real Apple sign-in, existing books, new-account setup, save/reload,
   coach/wristband PDF generation, and Team snapshot publication on the new host.
   If anything fails, restore both origin variables and the previous deployment.
5. Only after those checks, redirect old browser entry pages to the new website.
   **Do not redirect `/api/*`**: native clients still use the documented Pages
   origin, and renderer callbacks do not follow redirects. Keep the old host's
   read routes and in-flight callbacks operational. Coordinate any future API
   origin change with the app team; the shared route contract stays unchanged.

Setup references: [Cloudflare Pages custom domains](https://developers.cloudflare.com/pages/configuration/custom-domains/)
and [Apple web sign-in configuration](https://developer.apple.com/help/account/capabilities/configure-sign-in-with-apple-for-the-web/).

## Architecture

```
Browser → Cloudflare Pages (static HTML)
        → Pages Functions (authentication, saves, job ownership and quotas)
        → Account R2 bucket (credentials + saved playbooks)
        → Job R2 bucket (uploads, rendered plays, status + PDFs)
        → GitHub Actions (job-bucket credentials only)
        → Pages Functions /api/status + /api/download (owner checked)
```

Keep the account and job buckets separate in production. User-controlled PPTX
files are parsed by LibreOffice, Poppler, Pillow and python-pptx in the Actions
runner; that runner must not have credentials for password records, saved
playbooks, or the session-signing key.

### Team app integration (local implementation, not yet shipped)

`app-publications.js` reserves a publication against the saved source revision,
validates the owned render job, and copies checksum-bound PNG/PDF assets into
immutable account snapshots. A conditional Team catalog write changes the current
snapshot and default book together only after every asset is present. Failed,
cancelled, superseded or stale renders leave the previous publication visible.

`GET /api/app/playbooks/{teamId}` returns the visible snapshot manifests and
default book. `GET /api/app/playbooks/{teamId}/{bookId}/{snapshotId}/{assetId}`
streams a verified private asset. Both check the caller's GSS bearer through the
existing `/v2/me` and `/v2/teams/get` routes; parents do not need editor accounts.
Coaches-only publications require Team manager authority, and old snapshots are
not downloadable after a replacement. No public bucket URL is returned.

The existing GitHub renderer now supports completion via
`POST /api/app-publication/complete` after it uploads the PDFs. Its one-hour,
one-job signed capability is separate from the coach's GSS session, which remains
encrypted in private account storage. The callback checks current manager access
again; a lost ACK retries the same publication, and an uncertain outcome is shown
as unconfirmed rather than successful. Set the Actions variable
`PLAYBOOK_PUBLIC_ORIGIN` to the exact HTTPS editor origin (no path/trailing slash);
the callback never follows redirects or accepts a job-provided destination.

Apple sign-in now retains its verified GSS session encrypted in the private
`AUTH_STATE_BUCKET`, bound to the exact HttpOnly editor cookie, account and origin
for at most one hour. The browser and renderer never receive that token. New
account setup uses a ten-minute private handoff; sign-out deletes the session
grant. A rotated/disabled/deleted account cannot read it. Older web sessions can
still edit, but need Apple sign-in again before publishing.

`POST /api/app-publication/teams` provides one page of managed Teams through
existing GSS identity/Team-list routes. Same-origin `/api/generate` accepts
`options.appPublication` with `teamId`, `sourceBookId`, `sourceRevision`,
`coachesOnly` and `makeDefault`. It checks the saved included-play set and coach
cards, stores the private `app-publication.json` capability, and sets
`publicationId` to its server-generated job ID. Neither credential enters public
job status or the GitHub dispatch payload. Accepted jobs finish independently of
browser logout; completion still rechecks manager authority and account liveness.

The editor's **Make available in GSS app** action saves the exact current revision,
lets the manager choose a Team, and defaults to all Team members. **Coaches only**
and **Open this book by default** are optional. It publishes only included plays,
preserving source order and printed numbers, with the relevant coach PDFs. Edits
during preparation abort before submission; a completed render is not advertised
as published until its matching publication receipt arrives. Expired sign-in and
unconfirmed publication retain the editor and available PDFs.

The native Team screen remains to be connected.
Production activation also requires verification
that the account and job bindings really target separate buckets and that the
render runner has job-only credentials; distinct binding names alone are not proof.

## GSS Playbook Editor

The browser-based **GSS Playbook Editor** lives at `/editor`. Sign in at `/`,
choose **Playbook Editor**, drag the player chips into position, draw routes,
lines and labels, and generate the same four PDFs without PowerPoint.

For the shortest path, choose a playbook, check the plays to include, and use
**Create coach card** in the top bar. **Preview coach card** shows the selected
diagrams before generation. Coach PDFs are selected by default; wristband sheets
are optional. Download the resulting PDFs and print at 100% scale.

The editor supports both common formats:

- **5v5 offense:** `C`, `1`, `2`, `3` and `QB`; **5v5 defense:** `1`–`5`
- **6v6 offense:** `1`–`5` and `QB`; **6v6 defense:** `1`–`5` and `N`

New plays default to 5v5, and the editor saves the coach's latest selection for
future plays. The format is also saved with each play, so changing the selection
does not alter existing or duplicated diagrams.

Each account can keep up to 20 named playbooks. The selector at the top of the
editor sidebar switches between them, and **New** creates an empty playbook with
a chosen 5v5 or 6v6 starting format. Seasons are intentionally part of the name
in this first version (for example, `Fall 2026 5v5`). **Rename** changes only the
catalog label; every playbook keeps its own plays, numbering, bench, format
preference, backups and generated PDFs. Existing single-playbook accounts are
adopted automatically as `My Playbook` without moving or rewriting their data.
Playbooks created after that original can be deleted by typing their exact name
to confirm; the original can instead be renamed and reused. Export first if the
plays may be needed again. Each JSON backup includes its source playbook name
and can be shared with another coach or imported into another playbook or account.

- **Apple-only auth**: uses the existing GSS Services ID and backend verifier,
  so the native app and website resolve to the same GSS identity. New coaches
  use the same Continue with Apple button to create an account. Previously
  linked accounts keep their local user ID and saved playbooks unchanged.
  Playbook storage remains separate; app viewing is a future integration. See
  [Apple setup](docs/apple-sign-in.md) and the
  [GSS iPad integration design](docs/GSS-PLAYBOOK-IPAD-INTEGRATION.md).
- **Retired email auth**: email registration, password sign-in, password resets,
  recovery codes and new legacy-account linking are disabled by default, including
  direct API calls. Old password sessions are rejected; existing Apple sessions
  remain valid. The tested legacy backend is retained only for a controlled
  migration/rollback with `LEGACY_EMAIL_AUTH_ENABLED="true"`; no public UI exposes
  it. Leave that variable unset or false in production. Apple unavailability
  does not silently enable password login.
- **Sessions and deletion**: sessions are HMAC-signed and account/version checked.
  Deletion requires recent Apple authentication and typed confirmation. It first
  blocks the account and saves a durable job inventory, then removes its playbooks
  and job payloads. Cleanup is idempotent; only a minimal credential tombstone
  remains after completion.
- **R2 keys**:
  - `auth/secret` — legacy session signing secret fallback; use `SESSION_SECRET`
    in production
  - `users/byemail/<sha256(email)>.json` — credential record (userId, salt, hash)
  - `users/byapple/<GSS account key>.json` — Apple-only account or index to an explicitly linked legacy account
  - `accounts/<userId>/playbook.json` — backward-compatible default playbook
  - `accounts/<userId>/playbooks/catalog.json` — names and immutable playbook IDs
  - `accounts/<userId>/playbooks/items/<playbookId>.json` — additional playbooks
- **Images-mode jobs**: the editor exports each play to PNG (`01.png`–`16.png`
  offense, `D1.png`–`D6.png` defense). The job bucket stores immutable ownership
  metadata, images and status under `jobs/<jobId>/`. The same generator produces
  the PDFs without running LibreOffice.

## Local development

```bash
python3.11 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python pipeline/playbook_pipeline.py <playbook.pptx> [output_dir]
```

Requires Python 3.11+, LibreOffice and Poppler (`pdftoppm`). Every run uses an
isolated directory under `_playbook_work/`; artifacts from an older deck are
never reused. The pipeline rejects unsafe/oversized PPTX archives, excessive
slide/play counts and images with unsafe dimensions.

### PowerPoint (PPTX) Import behavior

Public PPTX-to-PDF conversion is deterministic; it does not use an LLM to
interpret play marks or player positions. The pipeline identifies the largest
top-level PowerPoint rectangle-family shape on each play slide (including
standard, rounded, and snipped-corner rectangles), renders the visible slide,
and crops that rendering to the field. Because it preserves the drawing rather
than counting or relabeling players, it accepts both 5v5 and 6v6 decks without a
separate format setting. If a deck has no recognized `OFFENSE` divider, valid
play slides before its first `DEFENSE` divider are treated as offense; a
successful conversion warns when it uses this fallback or skips likely plays.
A fully headerless deck remains offense-only. For explicitly sectioned decks,
use nearly empty `OFFENSE` and `DEFENSE` divider slides and start with the
appropriate divider. PowerPoint (PPTX) Import
supports up to 64 offense plays (16 per coach-card page and 8 per wristband page)
and 24 defense plays (6 per coach-card page and 8 per wristband page). See the
[PowerPoint (PPTX) Import Guide](dashboard/pptx-guide.html) for example slides and known
failure cases.

Convert a supported PPTX into an editor JSON backup with:

```bash
python pipeline/pptx_to_editor.py <playbook.pptx> <playbook.json>
```

## Tests

Team publishing and native reads share one [v1 route contract](docs/TEAM-PLAYBOOK-API-V1.md).
The [v1 product cut](docs/GSS-PLAYBOOK-IPAD-V1-CUT.md) overrides the older integration
proposal. Greg owns site deployment; local tests are not production acceptance.

```bash
python -m unittest discover -s tests/pipeline -v
node --test tests/api/*.test.mjs tests/frontend/*.test.mjs tests/workflows/*.test.mjs
```

CI runs these tests plus Python compilation and JavaScript syntax checks on
every push and pull request.

The local Mac producer/consumer gate compiles the **actual** app model and
feeds it manifests from the **actual** website snapshot builder, with PNG/PDF
byte, hash and decode verification (no copied wire-model fixture):

```bash
FLAG_APP_ROOT=/path/to/flag-app/worktree node tests/integration/app_snapshot_native.mjs
```

It requires Xcode and the named app checkout, fails rather than skips missing
prerequisites, and retains source hashes, synthetic media and results under
`output/checks/snapshot-native-*`. It does not prove deployment, membership,
offline storage or phone UI; those remain separate gates. PPTX/PDF import
integration is deferred per Greg's later 11/1 correction; qualify editor
publishing first.

The Team publishing browser gate is `tests/frontend/editor_publication_browser.mjs`.
Run it against a local static `dashboard/` server on port 8769 with Playwright
available (`PLAYWRIGHT_MODULE` may point to an existing installation and
`CHROME_EXECUTABLE` to installed Chrome). It intercepts all APIs with synthetic
fixtures, blocks non-local traffic, checks real PNG multipart submission and
responsive dialogs, and saves screenshots/receipt under `UI_REVIEW_DIR`. This
local gate does not replace production membership, bucket-isolation or physical
app acceptance.

## Production configuration

### Cloudflare Pages bindings and variables

- `PLAYBOOK_BUCKET` — permanent account-data R2 bucket
- `JOBS_BUCKET` — separate transient job R2 bucket
- `AUTH_STATE_BUCKET` — private, dedicated R2 bucket with a one-day lifecycle over the whole bucket: Apple replay markers and encrypted short-lived GSS web-session grants (when Apple is enabled); never accessible by the render runner
- `EMAIL_SERVICE` — production-only Service binding to the private
  `gss-playbook-email` Worker (legacy reset delivery; unused by Apple-only auth)
- `APPLE_ENABLED` — `true` for the production Apple-only site; complete
  [Apple setup](docs/apple-sign-in.md) before deployment
- `LEGACY_EMAIL_AUTH_ENABLED` — leave unset or `false`; only the exact string
  `true` re-enables the legacy backend for an operator-controlled migration
- `SESSION_SECRET` — exactly 64 hexadecimal characters. For an existing deployment,
  preserve the current value (including the R2 `auth/secret` fallback) so sessions
  remain valid. Only for a new installation, create with `openssl rand -hex 32`.
- `GITHUB_TOKEN` — token allowed to dispatch this repository's workflow
- `GITHUB_REPO` — optional `owner/repository` override
- `MAX_ACTIVE_JOBS_PER_USER` — optional, default `2`
- `MAX_DAILY_JOBS_PER_USER` — optional, default `20`
- `JOB_ACTIVE_MINUTES` — optional, default `30`
- `JOB_STALE_MINUTES` — optional terminal timeout for stuck status records,
  default `15` (keep above the 10-minute Actions timeout)

Before public traffic, configure Cloudflare edge rate-limit rules for
registration, login, password recovery and account deletion by IP. Also enforce
request-body limits at the edge for `/api/upload` (52 MB) and `/api/generate`
(62 MB): Pages Functions must parse multipart bodies before they can inspect decoded fields.
Application validation and per-account quotas remain the second layer; the
edge rules are a release requirement, not an optional tuning step.

### Legacy password-reset email

The public reset endpoints are disabled in Apple-only mode and do not send mail.
The following describes the retained service, not an active recovery option.

Outbound reset messages use Cloudflare Email Service through the route-less
Worker in `workers/email-sender/`. The Worker has no `workers.dev` or preview
URL, accepts only its two service-binding endpoints, owns a coarse rate-limit
binding, constructs links from the fixed production origin, and restricts the
email binding to `no-reply@greenwichsportssystems.com`. Pages never holds an
email API key and cannot choose the sender, subject, HTML, or link origin.
Pages schedules delivery after its uniform reset response, and the Worker
retries documented transient delivery failures three times. This lightweight
path fits the pilot; move delivery to a Queue/outbox before materially higher
volume or stronger delivery guarantees are required.

Email Sending requires the account-wide Workers Paid plan. Onboard and verify
`greenwichsportssystems.com` in Cloudflare Email Sending before deployment so
Cloudflare can install aligned SPF, DKIM, bounce-routing, and DMARC records.
This service is for transactional messages only, not marketing email.

### GitHub Actions secrets

- `R2_ENDPOINT`, `R2_ACCESS_KEY_ID`, `R2_SECRET_ACCESS_KEY`, `R2_BUCKET` — access
  to the **job bucket only**
- `CLOUDFLARE_API_TOKEN`, `CLOUDFLARE_ACCOUNT_ID` — Pages and private Worker
  deployment; the token needs Pages deployment and Workers Scripts edit access

GitHub repository variable `PLAYBOOK_PUBLIC_ORIGIN` must be
`https://playbook.greenwichpremierflagfootball.org` (HTTPS origin, no trailing slash or path).
Publication jobs check it before rendering; ordinary PDF generation does not
require it. A render result alone is not an acknowledgement of app publication.

### Migration/deployment order

1. If upgrading an existing deployment, copy the current `auth/secret` value
   into `SESSION_SECRET` exactly. Using a different value signs every user out.
2. Create a separate job bucket and bind it as `JOBS_BUCKET`.
3. Replace the Actions R2 token with credentials scoped only to that job bucket.
4. Add a one-day lifecycle rule to the whole job bucket. Account deletion keeps
   small cancellation/ownership tombstones long enough to stop an already
   dispatched worker, while immediately scrubbing uploaded files and PDFs. Its
   bounded cleanup inventory checks today and yesterday, so this lifecycle rule
   is required for older job payloads. If temporarily using a shared bucket,
   scope expiry to `jobs/` only—never `auth/`, `users/` or `accounts/`.
5. Only if restoring legacy email auth, enable Workers Paid, onboard
   `greenwichsportssystems.com` in Email Sending, and wait for its DNS checks.
6. For that legacy mode, deploy `workers/email-sender/`, then add the production Pages Service binding
   `EMAIL_SERVICE` targeting `gss-playbook-email`. Keep production email
   unbound from preview deployments.
7. Configure the remaining variables, secrets and edge rate limits above, then
   deploy `dashboard/`.
8. Verify new and returning Apple sign-in, rejection of retired auth endpoints
   and old password sessions, cross-account job denial, PPTX and editor-mode
   generation, PDF downloads, quota responses and account deletion in staging.
