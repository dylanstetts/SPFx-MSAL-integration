import { InteractionRequiredAuthError } from "@azure/msal-browser";
import { msalInstance } from "./msalInstance"; // You will need to set up this instance

export async function handleCaeChallenge<T>(requestFunction: () => Promise<T>): Promise<T> {
  try {
    return await requestFunction();
  } catch (error: any) {
    if (error instanceof InteractionRequiredAuthError) {
      // Prompt user to re-authenticate
      await msalInstance.acquireTokenPopup({ scopes: ["User.Read"] });
      // Retry the original request
      return await requestFunction();
    }
    throw error;
  }
}