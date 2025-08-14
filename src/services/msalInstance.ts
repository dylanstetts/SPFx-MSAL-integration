import { PublicClientApplication, Configuration } from "@azure/msal-browser";

// Replace these values with your Azure AD app registration details
const msalConfig: Configuration = {
  auth: {
    clientId: "325c06e1-62cb-40f9-8264-30b9a964078f", // e.g., "12345678-90ab-cdef-1234-567890abcdef"
    authority: "https://login.microsoftonline.com/0b9937b0-9a07-4ea3-8ea2-523264200b03", // or "common" for multi-tenant
    redirectUri: "https://mngenvmcap383095.sharepoint.com/SitePages/Home.aspx", // Update as needed for your app
  },
  cache: {
    cacheLocation: "localStorage", // or "sessionStorage"
    storeAuthStateInCookie: false,
  },
};

export const msalInstance = new PublicClientApplication(msalConfig);

// Add this function to ensure initialization
export async function ensureMsalInitialized() {
  if (!(msalInstance as any)._isInitialized) {
    await msalInstance.initialize();
  }
}