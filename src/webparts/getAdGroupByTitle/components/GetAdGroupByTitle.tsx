import * as React from 'react';
import styles from './GetAdGroupByTitle.module.scss';
import type { IGetAdGroupByTitleProps } from './IGetAdGroupByTitleProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { 
  TextField, 
  PrimaryButton, 
  DetailsList, 
  IColumn, 
  DetailsListLayoutMode,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Stack,
  SelectionMode,
  Panel,
  PanelType,
  IconButton
} from '@fluentui/react';
import { GraphService } from '../services/GraphService';
import { IGroup, IGroupSearchResult, IGroupMember, IGroupMembersResult } from '../models/IGroup';

interface IGetAdGroupByTitleState {
  searchTerm: string;
  searchResult: IGroupSearchResult;
  selectedGroup: IGroup | null;
  membersResult: IGroupMembersResult;
  showMembersPanel: boolean;
}

export default class GetAdGroupByTitle extends React.Component<IGetAdGroupByTitleProps, IGetAdGroupByTitleState> {
  private graphService: GraphService;

  constructor(props: IGetAdGroupByTitleProps) {
    super(props);

    this.state = {
      searchTerm: '',
      searchResult: {
        groups: [],
        loading: false,
        error: undefined
      },
      selectedGroup: null,
      membersResult: {
        members: [],
        loading: false,
        error: undefined
      },
      showMembersPanel: false
    };

    if (props.graphClient) {
      this.graphService = new GraphService(props.graphClient);
    }
  }

  private _onSearchTermChange = (event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>, newValue?: string): void => {
    this.setState({ searchTerm: newValue || '' });
  }

  private _onSearchGroups = async (): Promise<void> => {
    if (!this.state.searchTerm.trim()) {
      return;
    }

    this.setState({
      searchResult: {
        groups: [],
        loading: true,
        error: undefined
      }
    });

    try {
      const groups = await this.graphService.searchGroups(this.state.searchTerm);
      this.setState({
        searchResult: {
          groups,
          loading: false,
          error: undefined
        }
      });
    } catch (error) {
      this.setState({
        searchResult: {
          groups: [],
          loading: false,
          error: error.message || 'An error occurred while searching for groups'
        }
      });
    }
  }

  private _onShowMembers = async (group: IGroup): Promise<void> => {
    this.setState({
      selectedGroup: group,
      showMembersPanel: true,
      membersResult: {
        members: [],
        loading: true,
        error: undefined
      }
    });

    try {
      const members = await this.graphService.getGroupMembers(group.id);
      this.setState({
        membersResult: {
          members,
          loading: false,
          error: undefined
        }
      });
    } catch (error) {
      this.setState({
        membersResult: {
          members: [],
          loading: false,
          error: error.message || 'An error occurred while loading group members'
        }
      });
    }
  }

  private _onCloseMembersPanel = (): void => {
    this.setState({
      showMembersPanel: false,
      selectedGroup: null,
      membersResult: {
        members: [],
        loading: false,
        error: undefined
      }
    });
  }

  private _getColumns = (): IColumn[] => {
    return [
      {
        key: 'displayName',
        name: 'Display Name',
        fieldName: 'displayName',
        minWidth: 200,
        maxWidth: 300,
        isResizable: true
      },
      {
        key: 'mailNickname',
        name: 'Mail Nickname',
        fieldName: 'mailNickname',
        minWidth: 150,
        maxWidth: 200,
        isResizable: true
      },
      {
        key: 'mail',
        name: 'Email',
        fieldName: 'mail',
        minWidth: 200,
        maxWidth: 300,
        isResizable: true
      },
      {
        key: 'description',
        name: 'Description',
        fieldName: 'description',
        minWidth: 200,
        isResizable: true,
        isMultiline: true
      },
      {
        key: 'groupType',
        name: 'Type',
        fieldName: 'groupType',
        minWidth: 100,
        maxWidth: 150,
        onRender: (item: IGroup) => {
          if (item.groupTypes && item.groupTypes.includes('Unified')) {
            return 'Microsoft 365';
          } else if (item.securityEnabled && !item.mailEnabled) {
            return 'Security';
          } else if (item.mailEnabled && !item.securityEnabled) {
            return 'Distribution';
          } else if (item.mailEnabled && item.securityEnabled) {
            return 'Mail-enabled Security';
          }
          return 'Unknown';
        }
      },
      {
        key: 'actions',
        name: 'Actions',
        fieldName: 'actions',
        minWidth: 100,
        maxWidth: 120,
        onRender: (item: IGroup) => (
          <IconButton
            iconProps={{ iconName: 'People' }}
            title="View Members"
            ariaLabel="View Members"
            onClick={() => this._onShowMembers(item)}
          />
        )
      }
    ];
  }

  private _getMembersColumns = (): IColumn[] => {
    return [
      {
        key: 'displayName',
        name: 'Display Name',
        fieldName: 'displayName',
        minWidth: 200,
        maxWidth: 300,
        isResizable: true
      },
      {
        key: 'userPrincipalName',
        name: 'User Principal Name',
        fieldName: 'userPrincipalName',
        minWidth: 250,
        maxWidth: 350,
        isResizable: true
      },
      {
        key: 'mail',
        name: 'Email',
        fieldName: 'mail',
        minWidth: 200,
        maxWidth: 300,
        isResizable: true
      },
      {
        key: 'userType',
        name: 'Type',
        fieldName: 'userType',
        minWidth: 100,
        maxWidth: 150,
        onRender: (item: IGroupMember) => {
          if (item['@odata.type']) {
            if (item['@odata.type'].includes('user')) {
              return 'User';
            } else if (item['@odata.type'].includes('group')) {
              return 'Group';
            } else if (item['@odata.type'].includes('device')) {
              return 'Device';
            } else if (item['@odata.type'].includes('servicePrincipal')) {
              return 'Service Principal';
            }
          }
          return item.userType || 'Unknown';
        }
      }
    ];
  }

  public render(): React.ReactElement<IGetAdGroupByTitleProps> {
    const {
      description,
      isDarkTheme,
      environmentMessage,
      hasTeamsContext,
      userDisplayName
    } = this.props;

    const { searchTerm, searchResult, selectedGroup, membersResult, showMembersPanel } = this.state;

    return (
      <section className={`${styles.getAdGroupByTitle} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.welcome}>
          <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
          <h2>AD Group Search, {escape(userDisplayName)}!</h2>
          <div>{environmentMessage}</div>
          <div>Web part property value: <strong>{escape(description)}</strong></div>
        </div>
        
        <div style={{ margin: '20px 0' }}>
          <h3>Search Active Directory Groups</h3>
          <p>Search for AD groups by display name, mail nickname, or email address.</p>
          
          <Stack tokens={{ childrenGap: 10 }}>
            <TextField
              label="Search Term"
              placeholder="Enter group name, mail nickname, or email..."
              value={searchTerm}
              onChange={this._onSearchTermChange}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  this._onSearchGroups();
                }
              }}
            />
            
            <PrimaryButton
              text="Search Groups"
              onClick={this._onSearchGroups}
              disabled={!searchTerm.trim() || searchResult.loading}
            />
          </Stack>

          {searchResult.loading && (
            <div style={{ margin: '20px 0', textAlign: 'center' }}>
              <Spinner size={SpinnerSize.large} label="Searching groups..." />
            </div>
          )}

          {searchResult.error && (
            <MessageBar messageBarType={MessageBarType.error} style={{ margin: '20px 0' }}>
              {searchResult.error}
            </MessageBar>
          )}

          {!searchResult.loading && !searchResult.error && searchResult.groups.length === 0 && searchTerm && (
            <MessageBar messageBarType={MessageBarType.info} style={{ margin: '20px 0' }}>
              No groups found matching "{searchTerm}". Try a different search term.
            </MessageBar>
          )}

          {searchResult.groups.length > 0 && (
            <div style={{ margin: '20px 0' }}>
              <h4>Search Results ({searchResult.groups.length} groups found)</h4>
              <p>Click the people icon to view group members.</p>
              <DetailsList
                items={searchResult.groups}
                columns={this._getColumns()}
                layoutMode={DetailsListLayoutMode.justified}
                isHeaderVisible={true}
                selectionMode={SelectionMode.none}
              />
            </div>
          )}
        </div>

        <Panel
          isOpen={showMembersPanel}
          onDismiss={this._onCloseMembersPanel}
          type={PanelType.medium}
          headerText={selectedGroup ? `Members of ${selectedGroup.displayName}` : 'Group Members'}
          closeButtonAriaLabel="Close"
        >
          {membersResult.loading && (
            <div style={{ margin: '20px 0', textAlign: 'center' }}>
              <Spinner size={SpinnerSize.large} label="Loading group members..." />
            </div>
          )}

          {membersResult.error && (
            <MessageBar messageBarType={MessageBarType.error} style={{ margin: '20px 0' }}>
              {membersResult.error}
            </MessageBar>
          )}

          {!membersResult.loading && !membersResult.error && membersResult.members.length === 0 && (
            <MessageBar messageBarType={MessageBarType.info} style={{ margin: '20px 0' }}>
              This group has no members or you don't have permission to view them.
            </MessageBar>
          )}

          {membersResult.members.length > 0 && (
            <div style={{ margin: '20px 0' }}>
              <p>{membersResult.members.length} member(s) found</p>
              <DetailsList
                items={membersResult.members}
                columns={this._getMembersColumns()}
                layoutMode={DetailsListLayoutMode.justified}
                isHeaderVisible={true}
                selectionMode={SelectionMode.none}
              />
            </div>
          )}
        </Panel>
      </section>
    );
  }
}
