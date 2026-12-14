/**
 * Synthetic Microsoft Graph mail responses, shaped like GET /me/messages without
 * $select: every default property, Outlook-style HTML bodies with a quoted reply
 * and a signature. No real mailbox data.
 */

const id = (n: number) =>
  `AAMkAGI2THVSAAA${String(n).padStart(4, '0')}`.padEnd(140, 'x') + 'AAAEMAAA=';

const outlookHtml = (n: number) => `<html><head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<style type="text/css" style="display:none;"> P {margin-top:0;margin-bottom:0;} </style>
</head>
<body dir="ltr">
<div class="elementToProof" style="font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif; font-size: 12pt; color: rgb(0, 0, 0);">
Hi Sam,</div>
<div class="elementToProof" style="font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif; font-size: 12pt; color: rgb(0, 0, 0);">
<br></div>
<div class="elementToProof" style="font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif; font-size: 12pt; color: rgb(0, 0, 0);">
Feedback item ${n}: the summary export cuts the last paragraph when the text has a table. Steps are in the <a href="https://example.com/tickets/${n}" style="color: rgb(70, 120, 134);">ticket</a>. Could you check it this week?</div>
<div class="elementToProof" style="font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif; font-size: 12pt; color: rgb(0, 0, 0);">
<br></div>
<div class="elementToProof" style="font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif; font-size: 12pt; color: rgb(0, 0, 0);">
Thanks,<br>Anna</div>
<div id="Signature"><div style="font-family: Aptos, Calibri, sans-serif; font-size: 10pt;">-- <br>Anna Example | Product Owner<br>Example AG, Musterstrasse 1, 8000 Zurich<br><img src="https://example.com/logo.png" width="120" height="40"></div></div>
<div id="appendonsend"></div>
<hr style="display:inline-block;width:98%" tabindex="-1">
<div id="divRplyFwdMsg" dir="ltr"><font face="Calibri, sans-serif" style="font-size:11pt" color="#000000"><b>From:</b> Sam Doe &lt;sam@example.com&gt;<br>
<b>Sent:</b> Monday, December 7, 2026 09:12<br>
<b>To:</b> Anna Example &lt;anna@example.com&gt;<br>
<b>Subject:</b> Feedback round ${n}</font>
<div>&nbsp;</div></div>
<div><div dir="ltr">Hi Anna, any feedback on the new export?</div><div dir="ltr">Sam</div></div>
</body></html>`;

const addr = (name: string, address: string) => ({ emailAddress: { name, address } });

export function graphMessage(n: number): Record<string, unknown> {
  const messageId = id(n);
  return {
    '@odata.etag': `W/"CQAAABYAAAD${n}ixYW6jHzfxQAAAAMh+uX"`,
    id: messageId,
    createdDateTime: '2026-12-14T07:0' + (n % 10) + ':00Z',
    lastModifiedDateTime: '2026-12-14T07:0' + (n % 10) + ':05Z',
    changeKey: `CQAAABYAAAD${n}ixYW6jHzfxQAAAAMh+uX`,
    categories: [],
    receivedDateTime: '2026-12-14T07:0' + (n % 10) + ':00Z',
    sentDateTime: '2026-12-14T06:5' + (n % 10) + ':00Z',
    hasAttachments: n % 4 === 0,
    internetMessageId: `<DB9PR0${n}MB1234.eurprd0${n % 9}.prod.outlook.com>`,
    subject: `RE: Feedback round ${n}`,
    bodyPreview:
      `Hi Sam,\r\n\r\nFeedback item ${n}: the summary export cuts the last paragraph when the text has a table. ` +
      'Steps are in the ticket. Could you check it this week?\r\n\r\nThanks,\r\nAnna\r\n-- \r\nAnna Example | Product Owner\r\nExample AG',
    importance: 'normal',
    parentFolderId: 'AAMkAGI2THVSAAA='.padEnd(120, 'y'),
    conversationId: 'AAQkAGI2THVSAAA='.padEnd(116, 'z'),
    conversationIndex: 'AQHbS2r3k1x9QeOTxkW+5x3V0v8Qq7Ev',
    isDeliveryReceiptRequested: false,
    isReadReceiptRequested: false,
    isRead: n % 3 === 0,
    isDraft: false,
    webLink: `https://outlook.office365.com/owa/?ItemID=${encodeURIComponent(messageId)}&exvsurl=1&viewmodel=ReadMessageItem`,
    inferenceClassification: 'focused',
    body: { contentType: 'html', content: outlookHtml(n) },
    sender: addr('Anna Example', 'anna@example.com'),
    from: addr('Anna Example', 'anna@example.com'),
    toRecipients: [addr('Sam Doe', 'sam@example.com')],
    ccRecipients: [addr('Feedback List', 'feedback@example.com')],
    bccRecipients: [],
    replyTo: [],
    flag: { flagStatus: 'notFlagged' },
  };
}

/** A page of n messages as GET /me/messages returns it. */
export function graphMessagePage(n = 20): Record<string, unknown> {
  return {
    '@odata.context':
      "https://graph.microsoft.com/v1.0/$metadata#users('0f1e2d3c-aaaa-bbbb-cccc-1234567890ab')/messages",
    value: Array.from({ length: n }, (_, i) => graphMessage(i + 1)),
    '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/messages?$top=${n}&$skip=${n}`,
  };
}

/** The same page restricted to the fields of the upstream llmTip's recommended $select. */
export function graphMessagePageSelected(n = 20): Record<string, unknown> {
  const keep = [
    '@odata.etag',
    'id',
    'subject',
    'from',
    'toRecipients',
    'receivedDateTime',
    'bodyPreview',
    'isRead',
    'hasAttachments',
  ];
  const page = graphMessagePage(n);
  return {
    ...page,
    value: (page.value as Array<Record<string, unknown>>).map((m) =>
      Object.fromEntries(keep.map((k) => [k, m[k]]))
    ),
  };
}
