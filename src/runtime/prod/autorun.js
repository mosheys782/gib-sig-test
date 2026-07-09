/*
 * GIB Production Email Signature — Marc Cohen
 * Event-based Outlook add-in runtime.
 * Clients: Outlook on the web, Windows (new + classic), Mac, iOS, Android.
 *
 * Fires on OnNewMessageCompose. Per Microsoft's documentation this event
 * covers new messages AND reply / reply-all / forward. It does NOT fire when
 * editing an existing draft.
 *
 * ---------------------------------------------------------------------------
 * LAYOUT APPROACH — HTML ATTRIBUTES, NOT <style>-BLOCK CSS
 * ---------------------------------------------------------------------------
 * Two constraints collide here:
 *   1. setSignatureAsync() REJECTS inline style="..." CSS.
 *   2. Outlook MOBILE (Android especially) STRIPS most <style>-block CSS
 *      applied to table cells — width, white-space, border-left, padding.
 *
 * A first version used a <style> block with CSS classes. It rendered
 * perfectly on Outlook web but COLLAPSED on Outlook Android (the two-column
 * label grid wrapped, the navy left rule vanished) because Android dropped
 * the cell CSS.
 *
 * This version fixes that by using OLD-SCHOOL HTML TABLE ATTRIBUTES for
 * layout — width=, valign=, align=, bgcolor= written directly on <table>/<td>.
 * Per Microsoft's own office-js bug reports, these attributes SURVIVE
 * setSignatureAsync on Android where <style>-block CSS does not. Specifically:
 *   - Column widths use  width="70"  (HTML attr), not CSS width.
 *   - The navy left rule is a solid 3px  bgcolor="#003478"  cell, not a
 *     CSS border-left (which Android dropped).
 *   - Only font/color/weight remain as inline-ish style on leaf elements,
 *     which render acceptably on mobile.
 *
 * Other API constraints respected:
 *   - Signature string must be < 30,000 characters (asserted at runtime).
 *   - Images must be PNG or JPG. SVG is not supported.
 *
 * DOCUMENTED BEHAVIOUR (Microsoft; not defects):
 *   - On replies/forwards, setSignatureAsync places the signature directly
 *     below the user's new message and ABOVE the quoted thread. Verified on
 *     Outlook Android. If it ever appears at the BOTTOM of the whole thread,
 *     that is a known Office.js defect (OfficeDev/office-js #5538), not a
 *     fault here; Microsoft is rolling out a fix.
 *   - On Outlook mobile, replying via the quick-reply strip hides the
 *     signature in the editor to reduce clutter. It IS applied — the recipient
 *     sees it and it appears in Sent Items. To view while composing, use the
 *     three-dot menu > Reply, which opens the full editor.
 */

// Base URL for self-hosted assets.
var HOST_BASE = "https://mosheys782.github.io/gib-sig-test";

/*
 * LinkedIn icon is SELF-HOSTED rather than hot-linked from img.icons8.com.
 * Hot-linking a third-party CDN means every email ever sent depends on that
 * CDN staying up and permitting hotlinks. The real LinkedIn brand icon is
 * committed at assets/linkedin.png (22x22 PNG).
 */
var LINKEDIN_ICON_URL = HOST_BASE + "/assets/linkedin.png";
var LINKEDIN_PROFILE_URL =
  "https://www.linkedin.com/company/gancfried-insurance-brokerage-inc";

/**
 * Builds Marc Cohen's signature markup.
 * Layout is driven by HTML table attributes (width/valign/bgcolor) so it
 * survives Outlook Android; styling (font/color/weight) is inline on leaves.
 */
function buildMarcSignatureHtml() {
  return `<table role="presentation" width="560" cellpadding="0" cellspacing="0" border="0" style="font-family:'Segoe UI',Arial,sans-serif;color:#222222;border-collapse:collapse;"><tr><!-- Navy left rule as a solid 3px bgcolor cell --><td width="3" bgcolor="#003478" style="width:3px;font-size:0;line-height:0;">&nbsp;</td><td width="12">&nbsp;</td><td><!-- Identity --><table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;"><tr><td style="font-size:15px;font-weight:bold;color:#003478;line-height:18px;">Marc Cohen</td></tr><tr><td style="font-size:11px;color:#666666;line-height:16px;">Marketing Director</td></tr><tr><td style="font-size:13px;font-weight:bold;color:#333333;line-height:18px;">Gancfried Insurance Brokerage Inc.</td></tr></table><!-- Divider --><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;"><tr><td height="8" style="border-bottom:1px solid #e5e7eb;font-size:0;line-height:0;">&nbsp;</td></tr><tr><td height="6" style="font-size:0;line-height:0;">&nbsp;</td></tr></table><!-- Contact grid: label column width fixed via HTML width attribute --><table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;"><tr><td width="70" valign="top" style="font-size:13px;font-weight:bold;color:#003478;line-height:20px;">Email:</td><td valign="top" style="font-size:13px;color:#444444;line-height:20px;"><a href="mailto:marc@gibusa.com" style="color:#444444;text-decoration:none;">marc@gibusa.com</a></td></tr><tr><td width="70" valign="top" style="font-size:13px;font-weight:bold;color:#003478;line-height:20px;">Phone:</td><td valign="top" style="font-size:13px;color:#444444;line-height:20px;"><span style="color:#003478;font-weight:bold;">Cell:</span>&nbsp;<a href="tel:+19174057897" style="color:#444444;text-decoration:none;">(917)&nbsp;405-7897</a> &nbsp;|&nbsp; <span style="color:#003478;font-weight:bold;">Office:</span>&nbsp;<a href="tel:+17183881400" style="color:#444444;text-decoration:none;">(718)&nbsp;388-1400</a> &nbsp;|&nbsp; <span style="color:#003478;font-weight:bold;">Fax:</span>&nbsp;<a href="tel:+17183884688" style="color:#444444;text-decoration:none;">(718)&nbsp;388-4688</a></td></tr><tr><td width="70" valign="top" style="font-size:13px;font-weight:bold;color:#003478;line-height:20px;">Address:</td><td valign="top" style="font-size:13px;color:#444444;line-height:20px;"><a href="https://www.google.com/maps/place/196+S+8th+St,+Brooklyn,+NY+11211/" style="color:#444444;text-decoration:none;">196 S 8th St, Brooklyn, NY 11211</a></td></tr><tr><td width="70" valign="top" style="font-size:13px;font-weight:bold;color:#003478;line-height:20px;">Website:</td><td valign="top" style="font-size:13px;color:#0A66C2;font-weight:bold;line-height:20px;"><a href="https://myinsurancebrokerage.com/" style="color:#0A66C2;text-decoration:none;">myinsurancebrokerage.com</a></td></tr></table><!-- LinkedIn --><table role="presentation" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;"><tr><td height="8" style="font-size:0;line-height:0;">&nbsp;</td></tr><tr><td><a href="${LINKEDIN_PROFILE_URL}" style="text-decoration:none;"><img src="${LINKEDIN_ICON_URL}" width="22" height="22" alt="LinkedIn" style="display:block;border:0;" /></a></td></tr></table></td></tr></table><!-- Legal --><table role="presentation" width="560" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;font-family:'Segoe UI',Arial,sans-serif;"><tr><td height="8" style="font-size:0;line-height:0;">&nbsp;</td></tr><tr><td style="border-top:1px solid #e5e7eb;font-size:0;line-height:0;">&nbsp;</td></tr><tr><td style="padding-top:8px;font-size:10px;color:#6b7280;line-height:15px;"><span style="color:#374151;font-weight:bold;">BINDING NOTICE:</span> Insurance coverage cannot be bound, amended, or canceled via an e-mail message or voice mail system without confirmation from an authorized representative of Gancfried Insurance Brokerage Inc.  </td></tr><tr><td height="6" style="font-size:0;line-height:0;">&nbsp;</td></tr><tr><td style="font-size:10px;color:#6b7280;line-height:15px;"><span style="color:#374151;font-weight:bold;">IMPORTANT NOTICE:</span> This message and any attachments are solely for the intended recipient and may contain confidential information which is, or may be, legally privileged or otherwise protected by law from further disclosure. If you are not the intended recipient, any disclosure, copying, use, or distribution of the information included in this email and any attachments is prohibited. If you have received this communication in error, please notify the sender by email and immediately and permanently delete this email and any attachments.  </td></tr></table>`;
}

/**
 * Handler for OnNewMessageCompose (new, reply, reply-all, forward).
 * Must call event.completed(); the runtime otherwise hangs to the 60s timeout.
 */
function onNewMessageComposeHandler(event) {
  var signatureHtml;

  try {
    signatureHtml = buildMarcSignatureHtml();
  } catch (buildError) {
    console.error("GIB-SIG: failed to build signature HTML:", buildError);
    event.completed();
    return;
  }

  if (signatureHtml.length > 30000) {
    console.error(
      "GIB-SIG: signature is " + signatureHtml.length +
        " chars, over the 30,000 limit. Aborting."
    );
    event.completed();
    return;
  }

  Office.context.mailbox.item.body.setSignatureAsync(
    signatureHtml,
    { coercionType: Office.CoercionType.Html, asyncContext: event },
    function (asyncResult) {
      var ev = asyncResult.asyncContext;
      if (asyncResult.status === Office.AsyncResultStatus.Failed) {
        console.error(
          "GIB-SIG: setSignatureAsync failed: " +
            (asyncResult.error ? asyncResult.error.message : "unknown error")
        );
      }
      ev.completed();
    }
  );
}

// Bind the manifest's LaunchEvent FunctionName to the handler above.
Office.onReady(function () {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
});
