/**
 * @license
 * Copyright 2026 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */
import { execFileSync } from 'node:child_process';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';

const repoRoot = path.resolve(__dirname, '../../../..');

describe('scripts/release.js', () => {
  let root: string;

  beforeEach(() => {
    // release.js works relative to its own location, so run a copy of it in a
    // scratch root instead of writing to the repo's release/ directory.
    root = fs.mkdtempSync(path.join(os.tmpdir(), 'release-test-'));
    fs.cpSync(path.join(repoRoot, 'scripts'), path.join(root, 'scripts'), {
      recursive: true,
    });
    fs.copyFileSync(
      path.join(repoRoot, 'package.json'),
      path.join(root, 'package.json'),
    );
    fs.mkdirSync(path.join(root, 'workspace-server', 'dist'), {
      recursive: true,
    });
    fs.writeFileSync(
      path.join(root, 'workspace-server', 'dist', 'index.js'),
      '',
    );
    fs.writeFileSync(
      path.join(root, 'workspace-server', 'WORKSPACE-Context.md'),
      '',
    );
    fs.symlinkSync(
      path.join(repoRoot, 'node_modules'),
      path.join(root, 'node_modules'),
    );
  });

  afterEach(() => {
    fs.rmSync(root, { recursive: true, force: true });
  });

  it('builds the platform archive', () => {
    execFileSync(
      'node',
      [path.join(root, 'scripts', 'release.js'), '--platform=linux'],
      { cwd: root, stdio: 'pipe' },
    );

    const archive = path.join(
      root,
      'release',
      'linux.google-workspace-extension.tar.gz',
    );
    expect(fs.statSync(archive).size).toBeGreaterThan(0);
  }, 120000);
});
