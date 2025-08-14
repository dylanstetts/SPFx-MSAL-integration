import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react';

interface HeaderBarProps {
  currentUser: { id: string; displayName: string; mail?: string; userPrincipalName?: string };
  groups: Array<{ id: string; displayName: string; mail?: string }>;
  items: Array<any>;
  onGroupSelect: (groupId: string) => Promise<any>;
}

const HeaderBar: React.FC<HeaderBarProps> = ({ currentUser, groups, items, onGroupSelect }) => {
  const [selectedGroup, setSelectedGroup] = React.useState<any | null>(null);
  const [isPanelOpen, setIsPanelOpen] = React.useState<boolean>(false);

  const handleGroupClick = async (e: React.MouseEvent<HTMLSpanElement>) => {
    const groupId = e.currentTarget.getAttribute('data-group-id');
    if (!groupId) return;
    const details = await onGroupSelect(groupId);
    setSelectedGroup(details);
    setIsPanelOpen(true);
  };

  console.log("HeaderBar rendered", { currentUser, groups, items });

  return (
    <div style={{ background: 'var(--neutralLighter,#f3f2f1)', borderBottom: '1px solid #e1dfdd', padding: '8px 16px' }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 16 }}>
        <div style={{ fontWeight: 600 }}>Hello, {currentUser.displayName}</div>

        <div style={{ marginLeft: 'auto', display: 'flex', gap: 24 }}>
          <div>
            <div style={{ fontSize: 12, color: '#605e5c' }}>Your groups</div>
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              {groups.map(group => (
                <span
                  key={group.id}
                  className="group-link"
                  data-group-id={group.id}
                  onClick={handleGroupClick}
                  style={{ cursor: 'pointer', color: '#0078d4' }}
                >
                  {group.displayName}
                </span>
              ))}
              {groups.length === 0 && <span style={{ color: '#a19f9d' }}>none</span>}
            </div>
          </div>


          <div>
            <div style={{ fontSize: 12, color: '#605e5c' }}>Your recent items</div>
            <ul style={{ margin: 0, paddingLeft: 16 }}>
              {items.map(li => (
                <li key={li.id}>
                  {li?.fields?.Title ?? `(Item ${li.id})`} <span style={{ color: '#8a8886' }}>#{li.id}</span>
                </li>
              ))}
              {items.length === 0 && <li style={{ color: '#a19f9d' }}>no items</li>}
            </ul>
          </div>
        </div>
      </div>
      <Panel
        isOpen={isPanelOpen}
        onDismiss={() => setIsPanelOpen(false)}
        headerText={selectedGroup?.displayName || 'Group Details'}
        type={PanelType.smallFixedFar}
        isLightDismiss
      >
        {selectedGroup && (
          <div>
            <div><strong>Description:</strong> {selectedGroup.description || 'N/A'}</div>
            <div><strong>Visibility:</strong> {selectedGroup.visibility || 'N/A'}</div>
            <div><strong>Created:</strong> {selectedGroup.createdDateTime || 'N/A'}</div>
          </div>
        )}
      </Panel>
    </div>
  );
};

export default HeaderBar;


