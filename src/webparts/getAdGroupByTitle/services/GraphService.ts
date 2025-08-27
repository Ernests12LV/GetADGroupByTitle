import { MSGraphClientV3 } from '@microsoft/sp-http';
import { IGroup, IGroupMember } from '../models/IGroup';

export class GraphService {
  private graphClient: MSGraphClientV3;

  constructor(graphClient: MSGraphClientV3) {
    this.graphClient = graphClient;
  }

  public async searchGroups(searchTerm: string): Promise<IGroup[]> {
    if (!searchTerm || searchTerm.trim().length === 0) {
      return [];
    }

    try {
      // Search by display name using $filter
      const response = await this.graphClient
        .api('/groups')
        .version('v1.0')
        .select('id,displayName,mailNickname,description,mail,groupTypes,securityEnabled,mailEnabled')
        .filter(`startswith(displayName,'${searchTerm}') or startswith(mailNickname,'${searchTerm}') or startswith(mail,'${searchTerm}')`)
        .top(50)
        .get();

      return response.value as IGroup[];
    } catch (error) {
      console.error('Error searching groups:', error);
      throw new Error(`Failed to search groups: ${error.message}`);
    }
  }

  public async getGroupMembers(groupId: string): Promise<IGroupMember[]> {
    if (!groupId || groupId.trim().length === 0) {
      throw new Error('Group ID is required');
    }

    try {
      const response = await this.graphClient
        .api(`/groups/${groupId}/members`)
        .version('v1.0')
        .select('id,displayName,userPrincipalName,mail,userType')
        .top(100)
        .get();

      return response.value as IGroupMember[];
    } catch (error) {
      console.error('Error getting group members:', error);
      throw new Error(`Failed to get group members: ${error.message}`);
    }
  }

  public async getGroupByDisplayName(displayName: string): Promise<IGroup | null> {
    if (!displayName || displayName.trim().length === 0) {
      return null;
    }

    try {
      const response = await this.graphClient
        .api('/groups')
        .version('v1.0')
        .select('id,displayName,mailNickname,description,mail,groupTypes,securityEnabled,mailEnabled')
        .filter(`displayName eq '${displayName}'`)
        .get();

      const groups = response.value as IGroup[];
      return groups.length > 0 ? groups[0] : null;
    } catch (error) {
      console.error('Error getting group by display name:', error);
      throw new Error(`Failed to get group: ${error.message}`);
    }
  }

  public async getGroupById(groupId: string): Promise<IGroup> {
    if (!groupId || groupId.trim().length === 0) {
      throw new Error('Group ID is required');
    }

    try {
      const response = await this.graphClient
        .api(`/groups/${groupId}`)
        .version('v1.0')
        .select('id,displayName,mailNickname,description,mail,groupTypes,securityEnabled,mailEnabled')
        .get();

      return response as IGroup;
    } catch (error) {
      console.error('Error getting group by ID:', error);
      throw new Error(`Failed to get group: ${error.message}`);
    }
  }
}
