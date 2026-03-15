import { InteractionRequiredAuthError } from "@azure/msal-browser";

export async function getAccessToken(
  msalInstance: any,
  loginRequest: any
): Promise<string> {
  try {
    const result = await msalInstance.acquireTokenSilent({ ...loginRequest, forceRefresh: true });
    console.log('[Auth] Token scopes granted:', result.scopes);
    return result.accessToken;
  } catch (error) {
    if (error instanceof InteractionRequiredAuthError) {
      const result = await msalInstance.acquireTokenPopup(loginRequest);
      console.log('[Auth] Token scopes granted (popup):', result.scopes);
      return result.accessToken;
    }
    throw error;
  }
}

export async function callGraph(
  accessToken: string,
  endpoint: string,
  method: string = "GET",
  body?: any
) {
  const headers: Record<string, string> = {
    Authorization: `Bearer ${accessToken}`,
    "Content-Type": "application/json",
  };

  const options: RequestInit = { method, headers };
  if (body) {
    options.body = JSON.stringify(body);
  }

  const response = await fetch(
    `https://graph.microsoft.com/v1.0/${endpoint}`,
    options
  );
  return response.json();
}
