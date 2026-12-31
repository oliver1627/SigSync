"use strict";
const apiBaseUrl = 'https://sigsync-production-b3650bc3.up.railway.app';
async function getSignature(email) {
    const response = await fetch(`${apiBaseUrl}/api/signatures/${encodeURIComponent(email)}`);
    if (response.status === 404)
        return '';
    if (!response.ok)
        throw new Error(`SigSync signature lookup failed (${response.status}).`);
    const data = (await response.json());
    return data.signatureHtml || '';
}
async function onNewMessageComposeHandler(event) {
    const email = Office.context.mailbox.userProfile.emailAddress;
    try {
        const signatureHtml = await getSignature(email);
        if (signatureHtml) {
            await new Promise((resolve) => {
                Office.context.mailbox.item.body.setSignatureAsync(signatureHtml, { coercionType: Office.CoercionType.Html }, () => resolve());
            });
        }
    }
    finally {
        event.completed();
    }
}
Office.onReady(() => {
    Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
});
