import {
  AddBaseRecordCommand,
  type IBaseViewQueryResult,
  toNumericValue,
} from '@yudaocode/univer-bases';
import React from 'react';
import { BaseFieldTypeIcon, BasePlusIcon, BaseStarSvg } from '../../icons/base-icons';
import { useActiveBaseWorkspace } from '../hooks/useActiveBaseUnit';

const BANNER_GRADIENTS = [
  'linear-gradient(135deg, #2563eb 0%, #4f46e5 100%)',
  'linear-gradient(135deg, #059669 0%, #0d9488 100%)',
  'linear-gradient(135deg, #7c3aed 0%, #db2777 100%)',
  'linear-gradient(135deg, #d97706 0%, #ea580c 100%)',
  'linear-gradient(135deg, #0891b2 0%, #2563eb 100%)',
];

export const GalleryView: React.FC<{
  query: IBaseViewQueryResult;
}> = ({ query }) => {
  const { unit, commandService, selectionService } = useActiveBaseWorkspace();
  if (!unit) return null;
  const unitId = unit.getUnitId();

  const { table, view, visibleFields, rows } = query;
  const primaryField = table.fields[table.primaryFieldId] ?? visibleFields[0];
  const badgeFields = (
    view.cardVisibleFieldIds?.length
      ? view.cardVisibleFieldIds.map((fid) => table.fields[fid]).filter(Boolean)
      : visibleFields.filter((f) => f.id !== primaryField?.id).slice(0, 6)
  ).filter((f): f is NonNullable<typeof f> => Boolean(f));

  return (
    <div className="univer-bases-gallery" data-testid="bases-gallery-view">
      <div className="univer-bases-gallery__grid">
        {rows.map((row, idx) => (
          <div
            key={row.recordId}
            className="univer-bases-gallery__card"
            data-testid={`bases-gallery-card-${row.recordId}`}
            onClick={() => selectionService.openRecordDrawer(row.recordId)}
          >
            <div
              className="univer-bases-gallery__cover"
              style={{
                background: BANNER_GRADIENTS[idx % BANNER_GRADIENTS.length],
              }}
            >
              <span className="univer-bases-gallery__cover-index">#{idx + 1}</span>
            </div>

            <div className="univer-bases-gallery__body">
              <h4 className="univer-bases-gallery__title">
                {row.displayValues[primaryField.id] || '未命名记录'}
              </h4>

              <div className="univer-bases-gallery__fields">
                {badgeFields.map((bf) => {
                  const disp = row.displayValues[bf.id];
                  if (!disp) return null;

                  return (
                    <div key={bf.id} className="univer-bases-gallery__kv">
                      <span className="univer-bases-gallery__key">
                        <BaseFieldTypeIcon type={bf.type} />
                        <span>{bf.name}</span>
                      </span>
                      {bf.type === 'rating' ? (
                        <div className="univer-bases-rating-stars">
                          {Array.from(
                            { length: bf.config?.maxRating ?? 5 },
                            (_, sIdx) => (
                              <BaseStarSvg
                                key={sIdx}
                                filled={sIdx + 1 <= Math.round(toNumericValue(row.values[bf.id]) ?? 0)}
                              />
                            )
                          )}
                        </div>
                      ) : (
                        <span className="univer-bases-gallery__val">{disp}</span>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        ))}

        <button
          type="button"
          className="univer-bases-gallery__add-card"
          onClick={() => {
            commandService.syncExecuteCommand(AddBaseRecordCommand.id, {
              unitId,
              tableId: table.id,
              cells: { [primaryField.id]: '新建画廊卡片' },
              onCreated: (rid: string) => selectionService.openRecordDrawer(rid),
            });
          }}
        >
          <BasePlusIcon />
          <span>新增画廊卡片</span>
        </button>
      </div>
    </div>
  );
};
