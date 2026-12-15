import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';

export interface ITravelModuleProps {
  user: IUserInfo;
  context: WebPartContext;
  onNavigate?: (tab: string) => void;
}

export const TravelModule: React.FC<ITravelModuleProps> = ({ user }) => {
  return (
    <div style={{ padding: '24px' }}>
      <h2 style={{ margin: '0 0 8px 0', color: '#0f172a' }}>Travel Requests</h2>
      <p style={{ margin: 0, color: '#475569' }}>
        Travel module starter shell (logged in as {user.displayName || user.email}). Ready to build.
      </p>
    </div>
  );
};
