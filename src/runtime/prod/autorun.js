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
 * WHY THIS ISN'T A COPY-PASTE OF gib_signature_marc_cohen.html
 * ---------------------------------------------------------------------------
 * Office.context.mailbox.item.body.setSignatureAsync() does NOT support inline
 * CSS. The source file used 40 inline style="..." attributes (28 unique rules).
 * Each has been converted to a class rule in the internal <style> block below.
 * The rendered result is the same; the mechanism had to change.
 *
 * Other API constraints respected:
 *   - Signature string must be < 30,000 characters (asserted at runtime).
 *   - Images must be PNG or JPG. SVG is not supported.
 *   - mso-* properties were dropped: they are Word-only rendering hints and
 *     carried no meaning here.
 *
 * DOCUMENTED BEHAVIOUR (Microsoft; not defects):
 *   - On replies/forwards, setSignatureAsync places the signature directly
 *     below the user's new message and ABOVE the quoted thread. This is the
 *     correct, expected behaviour (verified on Outlook Android).
 *     NOTE: if the signature ever appears at the BOTTOM of the whole thread,
 *     that is a known Microsoft Office.js defect (see OfficeDev/office-js
 *     issue #5538), not a fault in this add-in. Microsoft is rolling out a fix.
 *   - On Outlook mobile, replying via the quick-reply strip hides the
 *     signature in the editor to reduce clutter. It IS applied — the recipient
 *     sees it and it appears in Sent Items. To view while composing, use the
 *     three-dot menu > Reply, which opens the full editor.
 */

// Base URL for self-hosted assets.
var HOST_BASE = "https://mosheys782.github.io/gib-sig-test";

/*
 * LinkedIn icon is SELF-HOSTED rather than hot-linked from img.icons8.com
 * (as the original did). Hot-linking a third-party CDN means every email ever
 * sent depends on that CDN staying up and permitting hotlinks. Self-hosting
 * removes that dependency.
 *
 * ACTION REQUIRED: replace assets/linkedin.png in the repo with the official
 * LinkedIn brand icon (22x22 or 44x44 PNG). The placeholder is not
 * production-quality.
 */
var LINKEDIN_ICON_URL = HOST_BASE + "/assets/linkedin.png";
var LINKEDIN_PROFILE_URL =
  "https://www.linkedin.com/company/gancfried-insurance-brokerage-inc";

/**
 * Internal stylesheet. Each class corresponds to one of the 28 unique inline
 * style rules extracted from the source signature.
 */
function buildSignatureCss() {
  return (
    "<style>" +
    /* [1] root table */
    ".gib-wrap{width:100%;max-width:560px;font-family:'Segoe UI','Helvetica Neue',Arial,sans-serif;color:#222;}" +
    /* [2] outer cell */
    ".gib-outer{padding:8px 0;}" +
    /* [3] card w/ navy left rule */
    ".gib-card{width:100%;border-left:3px solid #003478;}" +
    /* [4] card cell */
    ".gib-card-cell{padding:10px 12px;}" +
    /* [5] identity table */
    ".gib-identity{width:100%;border-collapse:collapse;}" +
    /* [6] identity cell */
    ".gib-identity-cell{padding:0 0 0 6px;}" +
    /* [7] name */
    ".gib-name{font-size:15px;line-height:18px;font-weight:700;color:#003478;}" +
    /* [8] job title */
    ".gib-title{font-size:11px;line-height:16px;color:#666;}" +
    /* [9] company */
    ".gib-company{font-size:13px;line-height:18px;color:#333;font-weight:600;letter-spacing:0.2px;}" +
    /* [10] divider table */
    ".gib-divider{width:100%;margin:4px 0;}" +
    /* [11] divider cell */
    ".gib-divider-cell{border-top:1px solid #e5e7eb;font-size:0;line-height:0;height:8px;}" +
    /* [12] contact table */
    ".gib-contact{width:100%;margin-top:0;border-collapse:collapse;}" +
    /* [13] label column */
    ".gib-label{width:72px;font-size:13px;line-height:20px;color:#003478;font-weight:700;white-space:nowrap;padding:0;}" +
    /* [14] value column */
    ".gib-value{font-size:13px;line-height:20px;color:#444;white-space:nowrap;}" +
    /* [15] links inside value column */
    ".gib-value a{color:#444;text-decoration:none;}" +
    /* [16] Cell/Office/Fax sublabels */
    ".gib-sublabel{color:#003478;font-weight:700;}" +
    /* [17] website cell */
    ".gib-web{font-size:13px;line-height:20px;color:#0A66C2;font-weight:700;white-space:nowrap;}" +
    /* [18] website link */
    ".gib-web a{color:#0A66C2;text-decoration:none;white-space:nowrap;}" +
    /* [19] separator dot cell */
    ".gib-dot-cell{padding:4px 0 2px 0;text-align:left;}" +
    /* [20] separator dot */
    ".gib-dot{font-size:12px;color:#d1d5db;line-height:12px;}" +
    /* [21] linkedin cell */
    ".gib-li-cell{padding-top:0;}" +
    /* [22] linkedin link */
    ".gib-li-link{text-decoration:none;}" +
    /* [23] linkedin img */
    ".gib-li-img{display:inline-block;border:0;vertical-align:middle;}" +
    /* [24] legal outer table */
    ".gib-legal-outer{width:100%;margin-top:8px;}" +
    /* [25] legal table */
    ".gib-legal{width:100%;max-width:560px;border-top:1px solid #e5e7eb;font-family:'Segoe UI','Helvetica Neue',Arial,sans-serif;}" +
    /* [26] legal cell */
    ".gib-legal-cell{padding-top:8px;font-size:10px;line-height:15px;color:#6b7280;}" +
    /* [27] legal heading strong */
    ".gib-legal-head{color:#374151;}" +
    /* [28] spacer between notices */
    ".gib-legal-gap{height:6px;line-height:6px;}" +
    "</style>"
  );
}

/**
 * Builds Marc Cohen's full signature markup.
 */
function buildMarcSignatureHtml() {
  return (
    buildSignatureCss() +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-wrap">' +
      '<tr><td class="gib-outer">' +

        /* ---------------- Card ---------------- */
        '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-card">' +
          '<tr><td class="gib-card-cell">' +

            /* Identity */
            '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-identity">' +
              '<tr><td valign="top" class="gib-identity-cell">' +
                '<div class="gib-name">Marc Cohen</div>' +
                '<div class="gib-title">Marketing Director</div>' +
                '<div class="gib-company">Gancfried Insurance Brokerage Inc.</div>' +
              "</td></tr>" +
            "</table>" +

            /* Divider */
            '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-divider">' +
              '<tr><td class="gib-divider-cell">&nbsp;</td></tr>' +
            "</table>" +

            /* Contact grid */
            '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-contact">' +

              /* Email */
              "<tr>" +
                '<td class="gib-label">Email:</td>' +
                '<td class="gib-value">' +
                  '<a href="mailto:marc@gibusa.com">marc@gibusa.com</a>' +
                "</td>" +
              "</tr>" +

              /* Phones — Cell | Office | Fax, non-breaking hyphens preserved */
              "<tr>" +
                '<td class="gib-label">Phone:</td>' +
                '<td class="gib-value">' +
                  '<span class="gib-sublabel">Cell:</span>&nbsp;' +
                  '<a href="tel:+19174057897">(917) 405&#8209;7897</a>&nbsp;&nbsp;|&nbsp;&nbsp;' +
                  '<span class="gib-sublabel">Office:</span>&nbsp;' +
                  '<a href="tel:+17183881400">(718) 388&#8209;1400</a>&nbsp;&nbsp;|&nbsp;&nbsp;' +
                  '<span class="gib-sublabel">Fax:</span>&nbsp;' +
                  '<a href="tel:+17183884688">(718) 388&#8209;4688</a>' +
                "</td>" +
              "</tr>" +

              /* Address */
              "<tr>" +
                '<td class="gib-label">Address:</td>' +
                '<td class="gib-value">' +
                  '<a href="https://www.google.com/maps/place/196+S+8th+St,+Brooklyn,+NY+11211/" target="_blank">' +
                    "196 S 8th St, Brooklyn, NY 11211</a>" +
                "</td>" +
              "</tr>" +

              /* Website */
              "<tr>" +
                '<td class="gib-label">Website:</td>' +
                '<td class="gib-web">' +
                  '<a href="https://myinsurancebrokerage.com/" target="_blank">myinsurancebrokerage.com</a>' +
                "</td>" +
              "</tr>" +

              /* Separator dot */
              "<tr>" +
                '<td colspan="2" class="gib-dot-cell"><span class="gib-dot">&bull;</span></td>' +
              "</tr>" +

              /* LinkedIn */
              "<tr>" +
                '<td colspan="2" class="gib-li-cell">' +
                  '<a href="' + LINKEDIN_PROFILE_URL + '" target="_blank" class="gib-li-link">' +
                    '<img src="' + LINKEDIN_ICON_URL + '" width="22" height="22" ' +
                    'alt="LinkedIn" class="gib-li-img" />' +
                  "</a>" +
                "</td>" +
              "</tr>" +

            "</table>" +
          "</td></tr>" +
        "</table>" +

        /* ---------------- Legal notices ---------------- */
        '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-legal-outer">' +
          "<tr><td>" +
            '<table role="presentation" cellpadding="0" cellspacing="0" border="0" class="gib-legal">' +
              '<tr><td class="gib-legal-cell">' +
                '<div><strong class="gib-legal-head">BINDING NOTICE:</strong> Insurance coverage ' +
                "cannot be bound, amended, or canceled via an e-mail message or voice mail system " +
                "without confirmation from an authorized representative of Gancfried Insurance " +
                "Brokerage Inc.</div>" +
                '<div class="gib-legal-gap">&nbsp;</div>' +
                '<div><strong class="gib-legal-head">IMPORTANT NOTICE:</strong> This message and ' +
                "any attachments are solely for the intended recipient and may contain confidential " +
                "information which is, or may be, legally privileged or otherwise protected by law " +
                "from further disclosure. If you are not the intended recipient, any disclosure, " +
                "copying, use, or distribution of the information included in this email and any " +
                "attachments is prohibited. If you have received this communication in error, " +
                "please notify the sender by email and immediately and permanently delete this " +
                "email and any attachments.</div>" +
              "</td></tr>" +
            "</table>" +
          "</td></tr>" +
        "</table>" +

      "</td></tr>" +
    "</table>"
  );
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

  // Hard API limit.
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
