
import {
  createNestablePublicClientApplication,
  InteractionRequiredAuthError
} from "./js/msal-browser.min.js";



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

export async function getAccessToken(scopes, msal) {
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
