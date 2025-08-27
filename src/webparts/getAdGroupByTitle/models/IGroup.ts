export interface IGroupMember {
  id: string;
  displayName: string;
  userPrincipalName?: string;
  mail?: string;
  userType?: string;
  '@odata.type'?: string;
}

export interface IGroup {
  id: string;
  displayName: string;
  mailNickname?: string;
  description?: string;
  mail?: string;
  groupTypes?: string[];
  securityEnabled?: boolean;
  mailEnabled?: boolean;
  members?: IGroupMember[];
}

export interface IGroupSearchResult {
  groups: IGroup[];
  loading: boolean;
  error?: string;
}

export interface IGroupMembersResult {
  members: IGroupMember[];
  loading: boolean;
  error?: string;
}
