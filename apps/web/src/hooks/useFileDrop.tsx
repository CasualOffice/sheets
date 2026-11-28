/**
 * Copyright 2026 Casual Office
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

import { useEffect, useRef, useState } from 'react';
import type { FUniver } from '@univerjs/core/facade';
import { useUniverAPI } from '../use-univer';
import { useWorkbook } from '../use-workbook';
import { useLoading, type LoadingCtxValue } from '../loading-context';
import { useAuth } from '../auth/auth-context';
import { navigate } from '../router';
import { loadSpreadsheetFile, toast } from '../shell/file-actions';
import { dropNavigationTarget } from './file-drop-route';

const SUPPORTED_EXTENSIONS = ['xlsx', 'ods', 'csv', 'tsv', 'tab', 'psv'];

/**
 * Returns whether the user is currently dragging files over the window. The
 * caller renders an overlay accordingly. The hook also intercepts the actual
 * `drop` event on `window` and routes the first supported file through the
 * shared open flow.
 *
 * Implementation note: `dragenter` / `dragleave` fire for every nested
 * element, so we use a counter rather than a boolean to know when the user
 * has actually left the window. Without the counter the overlay flickers as
 * the user moves between child elements.
 *
 * On the personal-mode `/home` / `/templates` list the editor isn't mounted,
 * so a drop there first navigates to the editor draft route and defers the
 * open until the editor's Univer API is up — otherwise the parsed workbook
 * has no editor to land in and the user sees nothing (issue #315).
 */
export function useFileDrop(): boolean {
  const api = useUniverAPI();
  const workbook = useWorkbook();
  const loading = useLoading();
  const auth = useAuth();
  const [dragging, setDragging] = useState(false);
  // A file dropped while the editor wasn't mounted, waiting for its API.
  const [pendingFile, setPendingFile] = useState<File | null>(null);

  // Read inside the window listener, which isn't re-bound on auth changes.
  // Same "personal active" gate RouteHost uses to show the list.
  const personalActiveRef = useRef(false);
  personalActiveRef.current = auth.state.kind === 'authenticated' || auth.state.kind === 'loading';

  useEffect(() => {
    if (!pendingFile || !api) return;
    setPendingFile(null);
    void openDroppedFile(pendingFile, api, workbook.replaceWorkbook, loading);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pendingFile, api, workbook.replaceWorkbook]);

  useEffect(() => {
    let depth = 0;
    const isFileDrag = (e: DragEvent) => Array.from(e.dataTransfer?.types ?? []).includes('Files');

    const onEnter = (e: DragEvent) => {
      if (!isFileDrag(e)) return;
      e.preventDefault();
      depth += 1;
      if (depth === 1) setDragging(true);
    };
    const onOver = (e: DragEvent) => {
      if (!isFileDrag(e)) return;
      // Required for `drop` to fire at all.
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    };
    const onLeave = (e: DragEvent) => {
      if (!isFileDrag(e)) return;
      depth = Math.max(0, depth - 1);
      if (depth === 0) setDragging(false);
    };
    const onDrop = async (e: DragEvent) => {
      if (!isFileDrag(e)) return;
      e.preventDefault();
      depth = 0;
      setDragging(false);
      const file = pickSupportedFile(e.dataTransfer?.files);
      if (!file) {
        // Styled in-app message instead of a native window.alert (jarring in
        // the desktop shell, unstyled everywhere).
        if (api)
          toast(
            api,
            `Drop a spreadsheet file (${SUPPORTED_EXTENSIONS.map((x) => `.${x}`).join(', ')}).`,
          );
        return;
      }
      loading.set({ fileName: file.name, sizeBytes: file.size, phase: 'reading' });
      const target = dropNavigationTarget(
        window.location.pathname,
        window.location.search,
        personalActiveRef.current,
      );
      if (target) {
        // The overlay is already up; the open itself runs once the editor's
        // API is available (effect above).
        setPendingFile(file);
        navigate(target);
        return;
      }
      await openDroppedFile(file, api, workbook.replaceWorkbook, loading);
    };

    window.addEventListener('dragenter', onEnter);
    window.addEventListener('dragover', onOver);
    window.addEventListener('dragleave', onLeave);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragenter', onEnter);
      window.removeEventListener('dragover', onOver);
      window.removeEventListener('dragleave', onLeave);
      window.removeEventListener('drop', onDrop);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [api, workbook.replaceWorkbook]);

  return dragging;
}

async function openDroppedFile(
  file: File,
  api: FUniver | null,
  replaceWorkbook: Parameters<typeof loadSpreadsheetFile>[2],
  loading: LoadingCtxValue,
): Promise<void> {
  try {
    await loadSpreadsheetFile(file, api, replaceWorkbook, (phase) => loading.set({ phase }));
    requestAnimationFrame(() => loading.set(null));
  } catch (err) {
    const msg = err instanceof Error ? `${err.name}: ${err.message}` : String(err);
    console.error('[drop] failed', err);
    loading.set({
      fileName: file.name,
      sizeBytes: file.size,
      phase: 'reading',
      error: msg,
    });
  }
}

function pickSupportedFile(list: FileList | undefined | null): File | null {
  if (!list) return null;
  for (const file of Array.from(list)) {
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    if (SUPPORTED_EXTENSIONS.includes(ext)) return file;
  }
  return null;
}
