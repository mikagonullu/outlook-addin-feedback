
import {
  createNestablePublicClientApplication,
  InteractionRequiredAuthError
} from "@azure/msal-browser";

const CLIENT_ID = "YOUR_CLIENT_ID";

let msalInstance = null;

export async function initializeAuth() {
  if (!msalInstance) {
    msalInstance =
      await createNestablePublicClientApplication({
        auth: {
          clientId: CLIENT_ID,
          authority:
            "https://login.microsoftonline.com/common"
        },
        cache: {
          cacheLocation: "localStorage"
        }
      });
  }

  return msalInstance;
}

export async function getAccessToken() {
  const msal = await initializeAuth();
  const request = {
    scopes
  };

  try {
    const result = await msal.acquireTokenSilent(request);
    return result.accessToken;
  } catch (error) {

    if (error instanceof InteractionRequiredAuthError) {
      const result = await msal.acquireTokenPopup(request);
      return result.accessToken;
    }
    throw error;
  }
}
