/*
 * GIB HTML Signature — Single-User Test Add-in
 * Event-based activation runtime.
 *
 * Fires on OnNewMessageCompose and injects a minimal HTML signature
 * via Office.context.mailbox.item.body.setSignatureAsync.
 *
 * PURPOSE OF THIS BUILD: prove whether the Outlook Android app renders
 * an injected HTML signature (text + one referenced image). This is a
 * diagnostic, not the final branded signature.
 *
 * API constraints being respected (per Microsoft docs):
 *   - HTML signature string limited to 30,000 characters.
 *   - No inline CSS supported by setSignatureAsync — use an internal
 *     <style> block instead. (This is why styling lives in a <style> tag.)
 *   - SVG not supported for images — PNG/JPG only.
 */

// The hosted logo URL. REPLACE https://mosheys782.github.io/gib-sig-test at deploy time with your
// GitHub Pages / Azure static host base URL (no trailing slash).
// Example final value: https://yourname.github.io/gib-sig-test/assets/test-logo.png
var LOGO_URL = "https://mosheys782.github.io/gib-sig-test/assets/test-logo.png";

/**
 * Builds the test signature HTML.
 * Uses an internal <style> block (NOT inline styles) because
 * setSignatureAsync strips/blocks inline CSS.
 */
function buildTestSignatureHtml() {
  var html =
    "<style>" +
    ".gib-sig{font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#1a1a1a;line-height:1.4;}" +
    ".gib-sig .name{font-weight:bold;font-size:14px;color:#0b3d67;}" +
    ".gib-sig .role{color:#555555;}" +
    ".gib-sig .divider{border:none;border-top:1px solid #cccccc;margin:6px 0;}" +
    ".gib-sig a{color:#0b3d67;text-decoration:none;}" +
    ".gib-sig .logo{margin-bottom:6px;}" +
    "</style>" +
    "<div class='gib-sig'>" +
    "<div class='logo'><img src='" + LOGO_URL + "' alt='Gancfried Insurance' width='140' height='40' /></div>" +
    "<div class='name'>Moshe Gancfried</div>" +
    "<div class='role'>Office Management &amp; IT</div>" +
    "<hr class='divider' />" +
    "<div>Gancfried Insurance Brokerage Inc.</div>" +
    "<div>196 S 8th St, Brooklyn, NY 11211</div>" +
    "<div>P: <a href='tel:+17183881400'>718-388-1400</a> &nbsp;|&nbsp; " +
    "<a href='mailto:moshe@gibusa.com'>moshe@gibusa.com</a></div>" +
    "<div>[ HTML SIGNATURE TEST — if you can see the logo above and this " +
    "formatting, Android rendered HTML successfully ]</div>" +
    "</div>";
  return html;
}

/**
 * Event handler mapped to OnNewMessageCompose in the manifest.
 * Must call event.completed() to signal completion (60s max runtime).
 */
function onNewMessageComposeHandler(event) {
  var signatureHtml = buildTestSignatureHtml();

  // Guard: stay under the 30,000-char API limit.
  if (signatureHtml.length > 30000) {
    console.error("Signature HTML exceeds 30,000 character limit; aborting.");
    event.completed();
    return;
  }

  Office.context.mailbox.item.body.setSignatureAsync(
    signatureHtml,
    { coercionType: Office.CoercionType.Html, asyncContext: event },
    function (asyncResult) {
      var ev = asyncResult.asyncContext;
      if (asyncResult.status === Office.AsyncResultStatus.Failed) {
        // Common failure: InvalidFormatError if the body is plain text,
        // or DataExceedsMaximumSize. Logged for the debug console.
        console.error(
          "setSignatureAsync failed: " +
            (asyncResult.error ? asyncResult.error.message : "unknown error")
        );
      } else {
        console.log("setSignatureAsync succeeded — signature injected.");
      }
      // Always complete the event, success or failure.
      ev.completed();
    }
  );
}

// Office is ready, then associate the handler.
// Office.actions.associate binds the manifest FunctionName to this handler.
Office.onReady(function () {
  // no-op; association below is what matters for event-based activation
});

if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
}
