import React from 'react';
import { BoardsDocImportModal } from './BoardsDocImportModal';
import { BoardsMermaidModal } from './BoardsMermaidModal';
import { BoardsPrintExportModal } from './BoardsPrintExportModal';
import { BoardsResourceModal } from './BoardsResourceModal';
import { BoardsVotingModal } from './BoardsVotingModal';

export const BoardsModalsHost: React.FC = () => {
  return (
    <>
      <BoardsMermaidModal />
      <BoardsVotingModal />
      <BoardsDocImportModal />
      <BoardsResourceModal />
      <BoardsPrintExportModal />
    </>
  );
};
