// Submit a message through Outlook on the web's own service.svc API, with the
// same captured first-party token the GAL uses. No SMTP is involved, so this
// works on tenants where SMTP AUTH is disabled.

import { owaServiceCall } from "../owa/owaClient.js";

function createItemBody(mime, bcc) {
  const message = {
    __type: "Message:#Exchange",
    MimeContent: {
      __type: "MimeContentType:#Exchange",
      CharacterSet: "UTF-8",
      Value: btoa(mime),
    },
  };
  // Exchange reads To and Cc from the MIME headers. Bcc is not in the MIME (it
  // would be visible to recipients), so it is passed separately.
  if (bcc.length) {
    message.BccRecipients = bcc.map(({ name, email }) => ({
      __type: "EmailAddress:#Exchange",
      Name: name || email,
      EmailAddress: email,
      RoutingType: "SMTP",
    }));
  }
  return {
    __type: "CreateItemJsonRequest:#Exchange",
    Header: { __type: "JsonRequestHeaders:#Exchange", RequestServerVersion: "Exchange2013" },
    Body: {
      __type: "CreateItemRequest:#Exchange",
      Items: [message],
      // Exchange stores the copy in Sent Items itself.
      MessageDisposition: "SendAndSaveCopy",
    },
  };
}

/**
 * Send one message. Resolves only when Exchange confirms it accepted it.
 * @param {object} account  OWA account (see lib/storage.js)
 * @param {string} mime     complete RFC 822 message as a binary string, no Bcc
 * @param {{name?: string, email: string}[]} bcc
 */
export async function sendMime(account, mime, bcc) {
  const { json } = await owaServiceCall(account, "CreateItem", createItemBody(mime, bcc));
  const body = json?.Body || json;
  const msg = body?.ResponseMessages?.Items?.[0] || body;
  if (msg?.ResponseClass !== "Success") {
    const code = msg?.ResponseCode || msg?.ResponseClass || "no confirmation in the response";
    throw new Error(`Exchange did not accept the message: ${code} ${msg?.MessageText || ""}`.trim());
  }
}
