/**
 * @license
 * Copyright 2026 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */
import { execFileSync } from 'node:child_process';
import * as path from 'node:path';

const script = path.resolve(
  __dirname,
  '../../../../scripts/next-release-tag.sh',
);

const next = (tags: string[]) =>
  execFileSync('bash', [script], { input: tags.join('\n') + '\n' })
    .toString()
    .trim();

describe('next-release-tag.sh', () => {
  it('adds one to the highest build number', () => {
    expect(
      next([
        'v0.0.8-activescott.5',
        'v0.0.8-activescott.6',
        'v0.0.8-activescott.4',
      ]),
    ).toBe('v0.0.8-activescott.7');
  });

  it('orders build numbers numerically, not as text', () => {
    expect(next(['v0.0.8-activescott.9', 'v0.0.8-activescott.10'])).toBe(
      'v0.0.8-activescott.11',
    );
  });

  it('ignores tags that are not releases of this series', () => {
    expect(
      next([
        'v0.0.8-activescott.6',
        'v0.0.8-activescott.7-rc1',
        'preview-2026-12-21',
        'v0.0.9',
      ]),
    ).toBe('v0.0.8-activescott.7');
  });

  it('fails when there is no tag to count from', () => {
    expect(() => next(['preview-2026-12-21'])).toThrow();
  });
});
