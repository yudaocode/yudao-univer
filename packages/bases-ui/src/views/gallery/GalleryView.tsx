import {
  AddBaseRecordCommand,
  extractHyperlinkValue,
  type IBaseAttachment,
  type IBaseViewQueryResult,
  type IGalleryViewConfig,
  isRelationalLinkField,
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
  const galCfg = (view.config ?? {}) as Partial<IGalleryViewConfig>;
  const primaryField =
    (galCfg.card?.titleFieldId ? table.fields[galCfg.card.titleFieldId] : undefined) ??
    table.fields[table.primaryFieldId] ??
    visibleFields[0];
  const coverFieldId = galCfg.coverFieldId ?? galCfg.card?.coverFieldId ?? view.galleryCoverFieldId;
  const coverField = coverFieldId ? table.fields[coverFieldId] : undefined;
  const explicitCardIds = galCfg.card?.fieldIds ?? view.cardVisibleFieldIds;
  const badgeFields = (
    explicitCardIds?.length
      ? explicitCardIds.map((fid) => table.fields[fid]).filter(Boolean)
      : visibleFields.filter((f) => f.id !== primaryField?.id).slice(0, 6)
  ).filter((f): f is NonNullable<typeof f> => Boolean(f));

  return (
    <div
      className="univer-bases-gallery"
      data-testid="bases-gallery-view"
      data-card-size={galCfg.cardSize ?? 'medium'}
    >
      <div className="univer-bases-gallery__grid">
        {rows.map((row, idx) => {
          const coverAtts =
            coverField?.type === 'attachment' && Array.isArray(row.values[coverField.id])
              ? (row.values[coverField.id] as IBaseAttachment[])
              : [];
          const coverImgSrc =
            coverAtts[0]?.thumbnail ?? coverAtts[0]?.url ?? coverAtts[0]?.source;

          return (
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
                {coverImgSrc ? (
                  <img
                    src={coverImgSrc}
                    alt={coverAtts[0]?.name || row.displayValues[primaryField.id] || ''}
                    style={{ width: '100%', height: '100%', objectFit: 'cover' }}
                  />
                ) : (
                  <span className="univer-bases-gallery__cover-index">#{idx + 1}</span>
                )}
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
                        {galCfg.showFieldNames !== false && (
                          <span className="univer-bases-gallery__key">
                            <BaseFieldTypeIcon type={bf.type} />
                            <span>{bf.name}</span>
                          </span>
                        )}
                        {bf.type === 'rating' ? (
                          <div className="univer-bases-rating-stars">
                            {Array.from(
                              { length: bf.config?.maxRating ?? 5 },
                              (_, sIdx) => (
                                <BaseStarSvg
                                  key={sIdx}
                                  filled={
                                    sIdx + 1 <= Math.round(toNumericValue(row.values[bf.id]) ?? 0)
                                  }
                                />
                              )
                            )}
                          </div>
                        ) : bf.type === 'progress' ? (
                          <div
                            data-testid="bases-progress-bar"
                            style={{ display: 'flex', alignItems: 'center', gap: 6, minWidth: 80 }}
                          >
                            <div
                              style={{
                                flex: 1,
                                height: 6,
                                borderRadius: 3,
                                backgroundColor: '#e2e8f0',
                                overflow: 'hidden',
                              }}
                            >
                              <div
                                style={{
                                  width: `${Math.max(0, Math.min(100, Math.round(toNumericValue(row.values[bf.id]) ?? 0)))}%`,
                                  height: '100%',
                                  backgroundColor: '#2563eb',
                                }}
                              />
                            </div>
                            <span className="univer-bases-gallery__val">{disp}</span>
                          </div>
                        ) : (bf.type === 'link' && !isRelationalLinkField(bf)) || bf.type === 'url' ? (
                          (() => {
                            const link = extractHyperlinkValue(row.values[bf.id]);
                            return link ? (
                              <a
                                href={link.url}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="univer-bases-link-text"
                                data-testid="bases-hyperlink-anchor"
                                onClick={(e) => e.stopPropagation()}
                              >
                                {link.text || link.url}
                              </a>
                            ) : (
                              <span className="univer-bases-gallery__val">{disp}</span>
                            );
                          })()
                        ) : (
                          <span className="univer-bases-gallery__val">{disp}</span>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          );
        })}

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
