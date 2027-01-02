"use strict";
const apiBaseUrl = 'https://sigsync-production-b3650bc3.up.railway.app';
let sigSyncClient;
// Nested app authentication: Outlook brokers the sign-in.
async function getSigSyncToken(interactive) {
    const clientId = '67a33ce2-369f-4ce2-8b62-ed86e8847da6';
    sigSyncClient = sigSyncClient || await msal.createNestablePublicClientApplication({ auth: {
        clientId, authority: 'https://login.microsoftonline.com/460ca94e-2a58-4367-9b27-e7d232c8f4b1' } });
    const request = { scopes: [`api://sigsync-production-b3650bc3.up.railway.app/${clientId}/access_as_user`],
        loginHint: Office.context.mailbox.userProfile.emailAddress };
    try {
        return (await sigSyncClient.ssoSilent(request)).accessToken;
    }
    catch (error) {
        if (!interactive)
            throw error;
        return (await sigSyncClient.acquireTokenPopup(request)).accessToken;
    }
}
async function getSignature(email) {
    const token = await getSigSyncToken(false);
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
        await notify('SigSync: step 1, signing in and fetching your signature…');
        const signatureHtml = await Promise.race([getSignature(email),
            new Promise((_, reject) => setTimeout(() => reject(new Error('Timed out after 20 seconds.')), 20000))]);
        await notify('SigSync: step 2, inserting your signature…');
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
            await notify('SigSync: signature added automatically.');
        }
        else {
            await notify(`SigSync: no published signature for ${email}`);
        }
    }
    catch (error) {
        console.error('SigSync could not insert the Outlook signature:', error);
        await notify(`SigSync error: ${error.errorCode || error.code || ''} ${error.message}`);
    }
    finally {
        event.completed();
    }
}
// Event-based activation can run without Office.onReady(), especially in
// classic Outlook for Windows. Register the manifest handler immediately.
Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
