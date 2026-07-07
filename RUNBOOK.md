# GIB HTML Signature — Single-User Android Test Runbook

## What this is (and is not)

This is a **diagnostic test**, scoped to **one mailbox**, to answer one
question that no documentation has definitively answered:

> Does the Outlook **Android** app render an injected HTML signature
> (formatted text + an image) via an event-based add-in?

It is **not** the final branded signature and **not** a company-wide
rollout. If Android renders the test signature, the production build
(cid-embedded logo, full branding, reply/forward handling) is the next
step. If Android does **not** render it, we've learned — cheaply — that
no add-in (yours, CodeTwo's, or anyone's) can put HTML into the Outlook
Android signature, and the answer becomes "iOS only."

---

## What Claude built vs. what you must do

**Claude built (done):**
- `manifest.xml` — event-based, mobile form factor, `OnNewMessageCompose`
- `src/runtime/autorun.js` — the handler that injects the signature
- `src/runtime/autorun.html` — runtime host page
- `assets/` — placeholder test logo + icons

**You must do (only you can — these are in your tenant/host):**
1. Host the files at an HTTPS URL
2. Fill in the two placeholders in the files
3. Confirm add-ins are enabled (a one-line check — no mobile toggle exists)
4. Deploy the add-in to **one user** via the M365 admin center
5. Test on an Android device and record the result

---

## Prerequisites

- You are a Microsoft 365 **Global Admin** or **Exchange Admin** (you are).
- One test mailbox (recommend a non-critical account, or your own).
- One Android device with the Outlook app, signed into that mailbox,
  updated to a current version (must be **≥ 4.2352.0** — the version where
  `setSignatureAsync` became supported in mobile Message Compose).
- A place to host static files over HTTPS. Easiest free option:
  **GitHub Pages**. Alternatives: Azure Static Web Apps, or any HTTPS
  web host you control (your GoDaddy host works if it serves HTTPS).

---

## STEP 1 — Generate a GUID for the add-in

The manifest needs a unique ID. Generate one:

- **Windows PowerShell:** `[guid]::NewGuid()`
- or online: any UUID v4 generator

Copy the value (looks like `3c4d…-…-…-…-…`). You'll paste it in Step 3.

---

## STEP 2 — Host the files

### Option A — GitHub Pages (recommended, free)

1. Create a new **public** GitHub repo, e.g. `gib-sig-test`.
2. Upload the entire folder contents (`manifest.xml`, `src/`, `assets/`)
   to the repo root.
3. In the repo: **Settings → Pages → Build and deployment**.
   Set **Source = Deploy from a branch**, **Branch = main**, **/ (root)**.
   Save.
4. Wait ~1–2 minutes. GitHub gives you a URL like:
   `https://YOURNAME.github.io/gib-sig-test`
   **This is your `{{HOST_BASE}}`** (no trailing slash).
5. Verify it works: open
   `https://YOURNAME.github.io/gib-sig-test/assets/test-logo.png`
   in a browser. You should see the blue test logo. If you get 404,
   Pages isn't serving yet — wait and retry.

> Note: the manifest itself does NOT need to be hosted — you upload it
> directly to the admin center in Step 5. But hosting it alongside is
> harmless and keeps everything together.

### Option B — Azure Static Web Apps / your own host

Serve the same folder structure over HTTPS. Your `{{HOST_BASE}}` is the
base URL up to (but not including) `/src` and `/assets`.

---

## STEP 3 — Fill in the placeholders

Edit **two files** and replace the placeholder tokens:

**`manifest.xml`** — replace:
- `{{ADDIN_GUID}}` → the GUID from Step 1
- `{{HOST_BASE}}` → your host base URL from Step 2 (every occurrence)

**`src/runtime/autorun.js`** — replace:
- `{{HOST_BASE}}` → same host base URL

> Tip: your text editor's Find & Replace on `{{HOST_BASE}}` across both
> files is the safe way. Double-check no `{{` remain.

If you hosted on GitHub Pages, **re-upload** the edited `manifest.xml`
and `autorun.js` so the hosted `autorun.js` has the real logo URL.
(The admin-center copy of the manifest you upload in Step 5 must be the
edited one too.)

---

## STEP 4 — Confirm add-ins are enabled (there is NO separate mobile toggle)

CORRECTION: An earlier version of this runbook told you to enable a
"mobile add-in" setting via `Set-OrganizationConfig -MobileAppEducationEnabled`.
That was wrong — `MobileAppEducationEnabled` is an unrelated education/help
feature and has no effect on add-ins. Per Microsoft's documentation, there
is **no distinct "enable mobile add-ins" parameter**. Instead:

  Microsoft centralized deployment (Step 5) covers Windows, Mac, web, AND
  — for Outlook add-ins specifically — iOS and Android. Deploying the
  add-in centrally to a user is what makes it available on Android.
  Mobile comes along automatically.

So Step 4 is just a one-line **check** (not a change): confirm the master
add-in switch `AppsForOfficeEnabled` is `$true`. It defaults to `$true`,
so this is almost certainly already fine.

```powershell
# Connect (installs module first if needed):
# Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser
Connect-ExchangeOnline -UserPrincipalName you@gibusa.com

# CHECK ONLY — confirm add-ins are globally enabled:
Get-OrganizationConfig | Format-List AppsForOfficeEnabled
```

- If it returns **True** → you're done with Step 4. Proceed to Step 5.
- If it returns **False** (unusual) → enable it:
  `Set-OrganizationConfig -AppsForOfficeEnabled:$true`
  (Microsoft advises against leaving this False; False blocks ALL add-ins
  for everyone.)

> GCC note (does not apply to you): some vendor docs mention
> `OutlookMobileGCCRestrictionsEnabled`. That is ONLY for Government
> Community Cloud tenants. This is a commercial tenant, and your earlier
> `Get-OrganizationConfig` output already showed that value as False, so
> it's irrelevant here — ignore it.

---

## STEP 5 — Deploy to ONE user (Integrated Apps / admin center)

This is where single-user scoping happens.

1. Go to **Microsoft 365 admin center** →
   **Settings → Integrated apps** (https://admin.microsoft.com).
2. Choose **Upload custom apps**.
3. Select **"Provide link to manifest file"** if your manifest is hosted,
   OR **"Upload manifest file (.xml)"** and select your edited
   `manifest.xml`.
4. On the deployment scope screen, choose **"Specific users/groups"** and
   enter **only the one test mailbox** (or a group with exactly one member).
   **Do NOT select "Entire organization."** This is what keeps the test
   to one user.
5. Accept permissions (`ReadWriteItem`) and finish.

> Event-based add-ins ONLY auto-launch when deployed by an admin this way.
> A user self-installing from the store will NOT trigger the event — so
> admin-center deployment is mandatory, not optional.

Deployment propagation: typically minutes, but Microsoft documents that a
centrally deployed add-in can take **up to 24 hours** to appear on all a
user's clients. If nothing happens on the device, give it time before
concluding failure.

---

## STEP 6 — Test on Android and record the result

On the Android device (signed into the test mailbox, Outlook app updated):

1. Fully close and reopen Outlook (or wait for add-in propagation).
2. Tap **New message** (compose).
3. Observe the signature area.

**Record which of these you see:**

| Result | What it means |
|---|---|
| ✅ Test logo image + formatted text (blue name, divider, links) | **Android renders HTML.** Proceed to production build. |
| ⚠️ Formatted text but **no image** (broken/missing logo) | Partial — HTML text works, hosted images blocked. Production would need cid-embedded images; worth a second test. |
| ⚠️ Plain text only, no formatting, no image | Android stripped HTML to plain text. Add-in ran but platform won't render HTML. |
| ❌ Nothing injected at all | Add-in didn't fire on mobile. Could be propagation, version, or mobile event-based not active for this tenant/client. |

> Known quirk from Microsoft's docs: on a **Reply/Forward**, the signature
> is added but **may not be visible until you expand the compose window to
> full screen.** For this test, use **New message**, not reply, to avoid
> that confusion.

> Known quirk from community reports: if the draft already contains a
> signature set on another platform (e.g. Outlook web), `setSignatureAsync`
> may **append** rather than replace. Start from a clean new message.

Take a screenshot of the compose window either way — that's the artifact
that tells us what to do next.

---

## Rollback / cleanup (when the test is done)

1. **Remove the add-in:** M365 admin center → Integrated apps → select
   "GIB Signature Test" → **Remove**.
2. **No mobile toggle to revert** — Step 4 was only a check, and you
   should leave `AppsForOfficeEnabled` at its default `$true` regardless.
3. GitHub repo / host can be deleted or left in place.

---

## Troubleshooting quick reference

- **Logo 404 in browser (Step 2.5):** Pages not serving yet, or wrong
  path. Confirm the file is at `/assets/test-logo.png` in the repo root.
- **Add-in never fires on Android:** (a) confirm Outlook app version
  ≥ 4.2352.0; (b) confirm the add-in actually deployed to this mailbox in
  Integrated apps and that `AppsForOfficeEnabled` is `$true`; (c) allow
  more propagation time (up to 24h);
  (d) confirm Step 5 scoped to the correct mailbox.
- **"Manifest invalid" at upload (Step 5):** the admin center runs full
  schema validation. If it rejects the `MobileFormFactor` block, that's
  the structural uncertainty flagged earlier — send Claude the exact
  error text and we'll correct the manifest against the reported issue.
- **Signature appears on desktop but not mobile:** tells us the add-in
  and injection logic are correct; the gap is specifically mobile
  rendering/activation — useful diagnostic on its own.

---

## What to bring back to Claude

Whatever the outcome, the useful things to report:
1. Which row of the Step 6 table you hit (+ screenshot).
2. Any error text from the admin center upload (Step 5).
3. Whether desktop/web compose shows the signature (quick cross-check:
   sideload to Outlook on the web too, or just note if it worked anywhere).

With that, the next move is clear: production branded build if Android
rendered it, cid-image retest if only the image failed, or the iOS-only
conclusion if Android stripped it.
