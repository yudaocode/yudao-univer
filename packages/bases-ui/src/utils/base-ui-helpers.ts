import { validateBaseTableName } from '@yudaocode/univer-bases';

export function getBaseTableNameErrorMessage(
  name: string,
  existingNames?: readonly string[]
): string | null {
  const result = validateBaseTableName(name, existingNames);
  if (result.valid) {
    return null;
  }
  switch (result.code) {
    case 'empty':
      return 'Table name cannot be empty.';
    case 'tooLong':
      return 'Table name cannot exceed 31 characters.';
    case 'leadingOrTrailingApostrophe':
      return 'Table name cannot start or end with an apostrophe.';
    case 'forbiddenCharacters':
      return 'Table name cannot contain : \\ / ? * [ ].';
    case 'duplicate':
      return 'A table with this name already exists.';
    default:
      return result.reason ?? 'Invalid table name.';
  }
}

export async function waitForBaseCanvasImages(
  root?: ParentNode | null,
  timeoutMs: number = 3000
): Promise<void> {
  const targetRoot: ParentNode | null =
    root !== undefined ? root : typeof document !== 'undefined' ? document : null;
  if (!targetRoot || typeof targetRoot.querySelectorAll !== 'function') {
    return;
  }

  const images = Array.from(targetRoot.querySelectorAll('img'));
  const pending = images.filter((img) => !img.complete);
  if (pending.length === 0) {
    return;
  }

  await Promise.all(
    pending.map(
      (img) =>
        new Promise<void>((resolve) => {
          let settled = false;
          const finish = () => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            img.removeEventListener('load', finish);
            img.removeEventListener('error', finish);
            resolve();
          };
          const timer = setTimeout(finish, Math.max(0, timeoutMs));
          img.addEventListener('load', finish, { once: true });
          img.addEventListener('error', finish, { once: true });
        })
    )
  );
}
