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

import { parseRoute } from '../router';

/** Editor route a drop on the `/home` file picker lands on: the transient
 *  draft, same as "+ New blank". The first Save mints the server row. */
export const DROP_EDITOR_ROUTE = '/sheet/new';

/**
 * Where a dropped spreadsheet must navigate before it is opened, or `null`
 * when the editor is already mounted and the file can load in place.
 *
 * `FileDropDriver` sits outside `RouteHost`, so the window-level drop fires
 * on the personal-mode `/home` and `/templates` lists too — where the editor
 * tree isn't rendered. Mirrors `RouteHost`'s gate: the list only replaces
 * the editor when a personal session is active (`authenticated` or the
 * initial `loading` probe). Non-personal deploys render the editor at `/`,
 * so they never navigate. Issue #315.
 */
export function dropNavigationTarget(
  pathname: string,
  search: string,
  personalActive: boolean,
): string | null {
  if (!personalActive) return null;
  const { kind } = parseRoute(pathname, search);
  return kind === 'home' || kind === 'templates' ? DROP_EDITOR_ROUTE : null;
}
