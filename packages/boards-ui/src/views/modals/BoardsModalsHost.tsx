import React from 'react';
import { BoardsDocImportModal } from './BoardsDocImportModal';
import { BoardsMermaidModal } from './BoardsMermaidModal';
import { BoardsVotingModal } from './BoardsVotingModal';

export const BoardsModalsHost: React.FC = () => {
  return (
    <>
      <BoardsMermaidModal />
      <BoardsVotingModal />
      <BoardsDocImportModal />
    </>
  );
};
