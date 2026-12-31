declare const Office: any;

const apiBaseUrl = 'https://sigsync-production-b3650bc3.up.railway.app';

type SignatureResponse = {
  signatureHtml?: string;
};

async function getSignature(email: string): Promise<string> {
  const response = await fetch(`${apiBaseUrl}/api/signatures/${encodeURIComponent(email)}`);
  if (response.status === 404) return '';
  if (!response.ok) throw new Error(`SigSync signature lookup failed (${response.status}).`);
  const data = (await response.json()) as SignatureResponse;
  return data.signatureHtml || '';
}

async function onNewMessageComposeHandler(event: any): Promise<void> {
  const email = Office.context.mailbox.userProfile.emailAddress;
  try {
    const signatureHtml = await getSignature(email);
    if (signatureHtml) {
      await new Promise<void>((resolve) => {
        Office.context.mailbox.item.body.setSignatureAsync(
          signatureHtml,
          { coercionType: Office.CoercionType.Html },
          () => resolve(),
        );
      });
    }
  } finally {
    event.completed();
  }
}

Office.onReady(() => {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
});
