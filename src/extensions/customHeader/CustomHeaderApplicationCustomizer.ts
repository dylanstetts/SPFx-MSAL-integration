import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import HeaderBar from '../../components/HeaderBar';
import { getGroupDetails, getGraphClient, getUser, getUserGroups, getUserListItems, resolveSite } from "../../services/graphService";

export interface ICustomHeaderApplicationCustomizerProperties {
  siteHostName?: string; // e.g. "mngenvmcap383095.sharepoint.com"
  sitePath?: string;     // e.g. "/" or "sites/Intranet"
  listId?: string;       // GUID of the list to surface items from
  maxItems?: number;     // items to show in the header
  maxGroups?: number;    // groups to show
}

const LOG_SOURCE = 'CustomHeaderApplicationCustomizer';

console.log("CustomHeaderApplicationCustomizer loaded");

export default class CustomHeaderApplicationCustomizer
  extends BaseApplicationCustomizer<ICustomHeaderApplicationCustomizerProperties> {

  private _topPlaceholder?: PlaceholderContent;

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized custom header application customizer');
    console.log("Properties:", this.properties);
    console.log("Context:", this.context);


    // Re-render when placeholders change (page transitions)
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceholders);

    // First render
    this._renderPlaceholders();
    return Promise.resolve();
  }

  private _renderPlaceholders = async (): Promise<void> => {
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );
    }

    if (!this._topPlaceholder?.domElement) return;

    // --- Add custom styles to the host (from spfxAppCustomizer)
    const host = this._topPlaceholder.domElement;
    host.style.position = 'relative';
    host.style.zIndex = '2000';
    host.style.pointerEvents = 'auto';

    // Pull data from Graph
    const siteHostName = window.location.hostname;
    const sitePath = getSiteRelativePath();
    console.log("SitePath: " + sitePath)
    const listId = this.properties.listId;  // optional unless you want list items
    console.log("ListID: " + listId)
    const maxItems = this.properties.maxItems ?? 5;
    const maxGroups = this.properties.maxGroups ?? 5;

    // Get a single Graph client for all needed scopes
    const client = await getGraphClient([
      "User.Read",
      "GroupMember.Read.All",
      "Sites.Read.All"
    ]);

    // Fetch user, groups, and items using the shared client
    const user = await getUser(client);
    const groups = await getUserGroups(maxGroups, client);

    let items: any[] = [];
    if (listId && listId != '00000000-0000-0000-0000-000000000000') {
      const { siteId } = await resolveSite(siteHostName, sitePath, client);
      items = await getUserListItems(siteId, listId, user.id, maxItems, client);
    }

    ReactDom.render(
    React.createElement(HeaderBar, {
        currentUser: user,
        groups,
        items,
        onGroupSelect: async (groupId: string) => {
          const client = await getGraphClient(["GroupMember.Read.All"]);
          return getGroupDetails(groupId, client);
        }
    }),
    this._topPlaceholder.domElement
    );

  };

  private _onDispose(): void {
    ReactDom.unmountComponentAtNode(this._topPlaceholder!.domElement!);
  }

}

function getSiteRelativePath(): string {
  // Example: /sites/Intranet/SitePages/Home.aspx => /sites/Intranet
  const path = window.location.pathname;
  const match = path.match(/^\/sites\/[^\/]+/);
  if (match) return match[0];
  // For root site: /
  return "/";
}


