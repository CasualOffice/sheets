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

/**
 * Issue #315 — a file dropped on the personal-mode `/home` list parsed but
 * never left the list. Lock the "navigate to the editor first" decision.
 */

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';

import { DROP_EDITOR_ROUTE, dropNavigationTarget } from './file-drop-route';

describe('dropNavigationTarget', () => {
  it('personal `/home` → editor draft', () => {
    assert.equal(dropNavigationTarget('/home', '', true), DROP_EDITOR_ROUTE);
    assert.equal(DROP_EDITOR_ROUTE, '/sheet/new');
  });

  it('personal `/templates` → editor draft', () => {
    assert.equal(dropNavigationTarget('/templates', '', true), DROP_EDITOR_ROUTE);
  });

  it('personal `/` (pre-redirect home) → editor draft', () => {
    assert.equal(dropNavigationTarget('/', '', true), DROP_EDITOR_ROUTE);
  });

  it('editor routes load in place', () => {
    assert.equal(dropNavigationTarget('/sheet/new', '', true), null);
    assert.equal(dropNavigationTarget('/sheet/abc123', '', true), null);
    assert.equal(dropNavigationTarget('/sheet/abc123', '?share=tok', true), null);
    assert.equal(dropNavigationTarget('/r/room-1', '', true), null);
  });

  it('non-personal deploys render the editor at `/` — no navigation', () => {
    assert.equal(dropNavigationTarget('/', '', false), null);
    assert.equal(dropNavigationTarget('/home', '', false), null);
    assert.equal(dropNavigationTarget('/templates', '', false), null);
  });
});
