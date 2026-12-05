
import {
  createNestablePublicClientApplication,
  InteractionRequiredAuthError,
  LogLevel
} from "@azure/msal-browser";



export async function initializeAuth() {
    let msalInstance = await createNestablePublicClientApplication({
        auth: {
        	clientId: "57d79841-c21d-4d38-bdb1-52c89dd96d83",
        	authority: "https://login.microsoftonline.com/common"
        },
		cache: {
			cacheLocation: "localStorage"
		},
		system: {
			loggerOptions: {
				logLevel: LogLevel.Verbose,
				loggerCallback: (level, message) => {
					console.log("[MSAL]", message);
				}
			}
		}
	});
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
