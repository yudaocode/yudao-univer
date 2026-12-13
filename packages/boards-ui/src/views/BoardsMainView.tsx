import React from 'react';
import { BoardsInfiniteCanvas } from './canvas/BoardsInfiniteCanvas';
import { BoardsStatusBar } from './footer/BoardsStatusBar';
import { BoardsLeftSidebar } from './left-sidebar/BoardsLeftSidebar';
import { BoardsModalsHost } from './modals/BoardsModalsHost';

export const BoardsMainView: React.FC = () => (
  <div
    className="yudao-boards-main-view"
    data-testid="boards-main-view"
    style={{
      display: 'flex',
      flexDirection: 'column',
      width: '100%',
      height: '100%',
      overflow: 'hidden',
    }}
  >
    <div style={{ display: 'flex', flex: 1, minHeight: 0, overflow: 'hidden' }}>
      <BoardsLeftSidebar />
      <div style={{ flex: 1, minWidth: 0, position: 'relative' }}>
        <BoardsInfiniteCanvas />
      </div>
    </div>
    <BoardsStatusBar />
    <BoardsModalsHost />
  </div>
);
