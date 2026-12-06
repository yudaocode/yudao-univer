import type zhCN from './zh-CN';

const locale: typeof zhCN = {
  bases: {
    defaultBaseName: 'Base',
    defaultTableName: 'Table',
    defaultPrimaryFieldName: 'Name',
    defaultGridViewName: 'Grid',
    fields: {
      text: 'Text',
      number: 'Number',
      currency: 'Currency',
      progress: 'Progress',
      percent: 'Percent',
      singleSelect: 'Single Select',
      multiSelect: 'Multi Select',
      date: 'Date',
      checkbox: 'Checkbox',
      rating: 'Rating',
      person: 'Person',
      group: 'Group',
      link: 'Link',
      recordLink: 'Record Link',
      attachment: 'Attachment',
      phone: 'Phone',
      email: 'Email',
      formula: 'Formula',
      numbering: 'Numbering',
      recordId: 'Record ID',
      createdBy: 'Created By',
      updatedBy: 'Updated By',
      createdAt: 'Created At',
      updatedAt: 'Updated At',
    },
    views: {
      grid: 'Grid',
      kanban: 'Kanban',
      calendar: 'Calendar',
      gallery: 'Gallery',
      gantt: 'Gantt',
      pivot: 'Pivot',
    },
    hierarchy: {
      parentFieldName: 'Parent',
      maxLevelsExceeded: 'Hierarchy depth cannot exceed 5 levels',
      cycleDetected: 'Circular hierarchy reference detected',
      selfParent: 'A record cannot be its own parent',
      missingParent: 'Target parent record does not exist',
      invalidField: 'Invalid hierarchy field',
    },
  },
};

export default locale;
