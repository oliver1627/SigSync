"use strict";
const apiBaseUrl = 'https://sigsync-production-b3650bc3.up.railway.app';
async function getSignature(email) {
    const token = await Office.auth.getAccessToken({ allowSignInPrompt: false });
  const response = await fetch(`${apiBaseUrl}/api/signatures/me`, { headers: { Authorization: `Bearer ${token}` } });
    if (response.status === 404)
        return '';
    if (!response.ok)
        throw new Error(`SigSync signature lookup failed (${response.status}).`);
    const data = (await response.json());
    return data.signatureHtml || '';
}
function notify(message) {
    return new Promise((resolve) => Office.context.mailbox.item.notificationMessages.replaceAsync('sigsync',
        { type: 'errorMessage', message: message.slice(0, 150) }, () => resolve()));
}
async function onNewMessageComposeHandler(event) {
    try {
        const email = Office.context.mailbox.userProfile.emailAddress;
        const signatureHtml = await getSignature(email);
        if (signatureHtml) {
            await new Promise((resolve, reject) => {
                Office.context.mailbox.item.body.setSignatureAsync(signatureHtml, { coercionType: Office.CoercionType.Html }, (result) => {
                    if (result.status === Office.AsyncResultStatus.Failed) {
                        reject(new Error(result.error.message));
                        return;
                    }
                    resolve();
                });
            });
        }
        else {
            await notify(`SigSync: no published signature for ${email}`);
        }
    }
    catch (error) {
        console.error('SigSync could not insert the Outlook signature:', error);
        await notify(`SigSync error: ${error.code || ''} ${error.message}`);
    }
    finally {
        event.completed();
    }
}
// Event-based activation can run without Office.onReady(), especially in
// classic Outlook for Windows. Register the manifest handler immediately.
Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
