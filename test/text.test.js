import { test } from 'node:test';
import assert from 'node:assert/strict';
import { chunk } from '../src/text.js';

test('chunk keeps messages under the Discord limit and fences balanced', () => {
  const long = '```\n' + 'x'.repeat(100).concat('\n').repeat(60) + '```';
  const parts = chunk(long, 500);
  assert.ok(parts.length > 1);
  for (const p of parts) {
    assert.ok(p.length <= 510, `len ${p.length}`);
    assert.equal((p.match(/```/g) || []).length % 2, 0, p.slice(0, 40));
  }
});
