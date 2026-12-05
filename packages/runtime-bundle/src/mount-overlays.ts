import {
  createIdempotentDispose,
  readBrowserSourceBytes as readSourceBytes,
  readBrowserSourceText as readSourceText,
} from '../browser-src/shared-hooks';
import {
  type ICollabPresenceBarHandle,
  mountCollabPresenceBar,
} from './collab-presence-ui';
import type { IDesignerHandle, IUniverHostAdapter } from './types';
import {
  type IWorktreeReviewDrawerHandle,
  mountWorktreeReviewDrawer,
} from './worktree-review-ui';

export function attachMountOverlays<TSnapshot>(
  container: HTMLElement,
  handle: IDesignerHandle<TSnapshot>,
  options?: Pick<IUniverHostAdapter<TSnapshot>, 'enableWorktreeReview' | 'collab'>
): IDesignerHandle<TSnapshot> {
  if (!options?.enableWorktreeReview && !options?.collab) {
    return handle;
  }

  let worktreeReview: IWorktreeReviewDrawerHandle<TSnapshot> | undefined;
  let collabBar: ICollabPresenceBarHandle<TSnapshot> | undefined;

  if (options.enableWorktreeReview) {
    const wtOpts =
      typeof options.enableWorktreeReview === 'object' ? options.enableWorktreeReview : {};
    worktreeReview = mountWorktreeReviewDrawer<TSnapshot>(container, handle, wtOpts);
  }

  if (options.collab) {
    collabBar = mountCollabPresenceBar<TSnapshot>(container, handle, options.collab);
  }

  const origDispose = handle.dispose.bind(handle);
  const wrappedDispose = createIdempotentDispose(() => {
    worktreeReview?.dispose();
    collabBar?.dispose();
    return origDispose();
  });

  Object.defineProperties(handle, {
    ...(worktreeReview
      ? {
          worktreeReview: {
            value: worktreeReview,
            enumerable: true,
            configurable: true,
          },
        }
      : {}),
    ...(collabBar
      ? {
          collabBar: {
            value: collabBar,
            enumerable: true,
            configurable: true,
          },
        }
      : {}),
    dispose: {
      value: wrappedDispose,
      enumerable: true,
      configurable: true,
      writable: true,
    },
  });

  return handle;
}

export { readSourceBytes, readSourceText };
