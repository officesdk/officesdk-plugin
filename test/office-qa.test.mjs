import test from 'node:test';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {PUBLIC_SKILL_NAMES} from '../scripts/public-skills.mjs';

test('Office QA remains opt-in outside the DSH public catalog', () => {
  assert.ok(!PUBLIC_SKILL_NAMES.includes('office-qa'));
});

test('Office QA checks saved files and refuses unsafe repairs', t => {
  const python = process.env.OFFICESDK_QA_PYTHON || 'python3';
  const run = args => spawnSync(python, ['-IB', ...args], {encoding:'utf8',timeout:60000});
  if (run(['-c','import lxml, openpyxl']).status !== 0 && !process.env.OFFICESDK_QA_PYTHON)
    return t.skip('Set OFFICESDK_QA_PYTHON to Python with lxml and openpyxl');
  const tests = run([fileURLToPath(new URL('office-qa/test_workflow.py', import.meta.url))]);
  assert.equal(tests.status, 0, tests.stderr);
});
