const authority = "https://login.microsoftonline.com/organizations/oauth2/v2.0";
const graphScope = "https://graph.microsoft.com/Mail.ReadWrite";

export const replyClientId = (
  import.meta.env.VITE_REPLY_INTERNAL_CLIENT_ID as string | undefined
)?.trim();

function base64Url(bytes: Uint8Array) {
  return btoa(String.fromCharCode(...bytes))
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
}

export async function getReplyAccessToken(loginHint: string): Promise<string> {
  if (!replyClientId) {
    throw new Error("Reply Internally needs a Microsoft Entra application ID.");
  }

  const redirectUri = new URL("./reply-auth.html", window.location.href);
  const verifier = base64Url(crypto.getRandomValues(new Uint8Array(32)));
  const state = base64Url(crypto.getRandomValues(new Uint8Array(32)));
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier));
  const challenge = base64Url(new Uint8Array(digest));

  const dialogUrl = new URL(redirectUri);
  dialogUrl.search = new URLSearchParams({
    code_challenge: challenge,
    login_hint: loginHint,
    state,
  }).toString();
  const code = await requestAuthorizationCode(dialogUrl, state);
  const tokenResponse = await fetch(`${authority}/token`, {
    method: "POST",
    body: new URLSearchParams({
      client_id: replyClientId,
      code,
      code_verifier: verifier,
      grant_type: "authorization_code",
      redirect_uri: redirectUri.href,
      scope: graphScope,
    }),
  });
  if (!tokenResponse.ok) {
    throw new Error("Microsoft sign-in could not be completed. Check the app registration and try again.");
  }
  const token: { access_token?: string } = await tokenResponse.json();
  if (!token.access_token) {
    throw new Error("Microsoft sign-in did not return a mailbox access token.");
  }
  return token.access_token;
}

function requestAuthorizationCode(url: URL, state: string): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(url.href, { height: 60, width: 35 }, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        reject(new Error("Outlook could not open the Microsoft sign-in window."));
        return;
      }

      const dialog = result.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (event) => {
        if (!("message" in event) || (event.origin && event.origin !== url.origin)) return;

        let message: { state?: string; code?: string; error?: string };
        try {
          message = JSON.parse(event.message);
        } catch {
          return;
        }
        if (!message || message.state !== state) return;
        if (typeof message.code === "string" && message.code) {
          resolve(message.code);
        } else {
          reject(new Error("Microsoft sign-in was canceled or permission was denied."));
        }
        dialog.close();
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        reject(new Error("The Microsoft sign-in window closed before sign-in completed."));
      });
    });
  });
}

export function runReplyAuthDialog() {
  const currentUrl = new URL(window.location.href);
  const params = currentUrl.searchParams;
  const state = params.get("state");
  const code = params.get("code");
  const error = params.get("error");

  if (state && (code || error)) {
    window.history.replaceState(null, "", currentUrl.pathname);
    Office.onReady(() => {
      Office.context.ui.messageParent(JSON.stringify({ state, code, error }));
    });
    return;
  }

  const challenge = params.get("code_challenge");
  if (!state || !replyClientId || !challenge) {
    document.body.textContent = "Open Reply Internally in Outlook to sign in.";
    return;
  }

  const authorizationUrl = new URL(`${authority}/authorize`);
  authorizationUrl.search = new URLSearchParams({
    client_id: replyClientId,
    code_challenge: challenge,
    code_challenge_method: "S256",
    login_hint: params.get("login_hint") ?? "",
    redirect_uri: `${currentUrl.origin}${currentUrl.pathname}`,
    response_mode: "query",
    response_type: "code",
    scope: graphScope,
    state,
  }).toString();
  window.location.replace(authorizationUrl.href);
}
