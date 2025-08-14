import { handleCaeChallenge } from "./caeHandler";
import { msalInstance, ensureMsalInitialized } from "./msalInstance";
import { Client } from "@microsoft/microsoft-graph-client";

// Helper to get an authenticated Graph client for a given set of scopes
export async function getGraphClient(scopes: string[]) {
  await ensureMsalInitialized();
  let account = msalInstance.getActiveAccount() || msalInstance.getAllAccounts()[0];

  // Use msalInstance.getInteractionInProgress() if available, or check the browser storage
  if (!account) {
    // Check for interaction in progress using the recommended pattern
    const interactionInProgress = sessionStorage.getItem("msal.interaction.status") === "inProgress";
    if (interactionInProgress) {
      console.warn("MSAL interaction already in progress, waiting...");
      throw new Error("MSAL interaction is currently in progress.");
    }
    try {
      const loginResponse = await msalInstance.loginPopup({ scopes });
      console.log("loginResponse", loginResponse);
      msalInstance.setActiveAccount(loginResponse.account);
      account = loginResponse.account;
      console.log("All accounts after login:", msalInstance.getAllAccounts());
    } catch (err) {
      console.error("Login failed:", err);
      throw err;
    }
  }

  // Now check again after login
  if (!account) {
    throw new Error("No account available after login.");
  }

  const response = await msalInstance.acquireTokenSilent({
    account,
    scopes,
  });

  return Client.init({
    authProvider: (done) => done(null, response.accessToken),
  });
}

// Get signed-in user's profile
export async function getUser(client?: any) {
  return handleCaeChallenge(async () => {
    const graphClient = client || await getGraphClient(["User.Read"]);
    return graphClient.api("/me?$select=id,displayName,mail,userPrincipalName").get();
  });
}

// Get user's group memberships
export async function getUserGroups(maxGroups: number, client?: any) {
  return handleCaeChallenge(async () => {
    const graphClient = client || await getGraphClient(["GroupMember.Read.All"]);
    const select = "id,displayName,mail,mailEnabled,securityEnabled,groupTypes";
    let url = `/me/memberOf/$/microsoft.graph.group?$select=${select}&$top=${Math.min(50, maxGroups)}`;
    const all: any[] = [];
    while (url && all.length < maxGroups) {
      const page = await graphClient.api(url).get();
      all.push(...page.value);
      url = page["@odata.nextLink"];
    }
    return all.slice(0, maxGroups);
  });
}

// Resolve SharePoint site by hostname and path
export async function resolveSite(hostname: string, path: string, client?: any) {
  if (!hostname || !path || typeof path !== "string") {
    console.error("resolveSite: hostname or path is missing or not a string", { hostname, path });
    throw new Error("Both hostname and path (as string) are required for resolveSite.");
  }

  let normalizedPath = (typeof path === "string" && path.length > 0 && path.charAt(0) === "/") ? path : `/${path}`;  normalizedPath = normalizedPath.replace(/\/+$/, ""); // Remove trailing slashes
  const apiPath = `/sites/${hostname}:${normalizedPath}`;
  console.log("resolveSite: calling Graph API with", apiPath);

  return handleCaeChallenge(async () => {
    const graphClient = client || await getGraphClient(["Sites.Read.All"]);
    const site = await graphClient.api(apiPath).get();
    return { siteId: site.id };
  });
}

// Get items created by the user from a list
export async function getUserListItems(siteId: string, listId: string, aadUserId: string, maxItems: number, client?: any) {
  return handleCaeChallenge(async () => {
    const graphClient = client || await getGraphClient(["Sites.Read.All"]);
    const selectFields = "Title,ID,Created";
    let url = `/sites/${siteId}/lists/${listId}/items?expand=fields(select=${selectFields})&$top=${Math.min(50, maxItems * 2)}`;
    const results: any[] = [];
    while (url && results.length < maxItems) {
      const page = await graphClient.api(url).get();
      if (Array.isArray(page.value)) {
        const mine = page.value.filter((li: any) => li && li.createdBy && li.createdBy.user && li.createdBy.user.id === aadUserId);
        results.push(...mine);
      } else {
        console.error("Expected page.value to be an array", page.value);
      }
      url = page["@odata.nextLink"];
    }
    return results.slice(0, maxItems);
  });
}

// Get Group details
export async function getGroupDetails(groupId: string, client?: any) {
  return handleCaeChallenge(async () => {
    const graphClient = client || await getGraphClient(["Group.Read.All"]);
    return graphClient.api(`/groups/${groupId}`).get();
  });
}