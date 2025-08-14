export interface GraphUser {
  id: string;
  displayName: string;
  mail?: string;
  userPrincipalName?: string;
}

export interface GraphGroup {
  id: string;
  displayName: string;
  mail?: string;
  mailEnabled?: boolean;
  securityEnabled?: boolean;
  groupTypes?: string[];
}

export interface GraphListItem {
  id: string;
  fields: {
    Title?: string;
    [key: string]: any;
  };
  createdBy?: {
    user?: {
      id: string;
    };
  };
}