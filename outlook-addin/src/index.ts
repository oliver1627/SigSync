declare const Office: any;

const apiBaseUrl = 'https://sigsync-production-b3650bc3.up.railway.app';

type SignatureResponse = {
  signatureHtml?: string;
};

async function getSignature(email: string): Promise<string> {
  const token = await Office.auth.getAccessToken({ allowSignInPrompt: false });
  const response = await fetch(`${apiBaseUrl}/api/signatures/me`, { headers: { Authorization: `Bearer ${token}` } });
  if (response.status === 404) return '';
  if (!response.ok) throw new Error(`SigSync signature lookup failed (${response.status}).`);
  const data = (await response.json()) as SignatureResponse;
  return data.signatureHtml || '';
}

async function onNewMessageComposeHandler(event: any): Promise<void> {
  try {
    const email = Office.context.mailbox.userProfile.emailAddress;
    const signatureHtml = await getSignature(email);
    if (signatureHtml) {
      await new Promise<void>((resolve, reject) => {
        Office.context.mailbox.item.body.setSignatureAsync(
          signatureHtml,
          { coercionType: Office.CoercionType.Html },
          (result: any) => {
            if (result.status === Office.AsyncResultStatus.Failed) {
              reject(new Error(result.error.message));
              return;
            }
            resolve();
          },
        );
      });
    } else {
      console.info(`No SigSync signature found for ${email}.`);
    }
  } catch (error) {
    console.error('SigSync could not insert the Outlook signature:', error);
  } finally {
    event.completed();
  }
}

// Event-based activation can run without Office.onReady(), especially in
// classic Outlook for Windows. Register the manifest handler immediately.
Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
