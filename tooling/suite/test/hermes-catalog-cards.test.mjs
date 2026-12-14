import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createCardRegistry} from '../../../catalog/hermes/desktop/card.mjs';

test('Hermes counts distinct mounted card ids within a single reply', () => {
  const track = createCardRegistry();
  const latest = {};
  const mount = (slot, session, delivery, id) =>
    track(session, delivery, id, multiple => { latest[slot] = multiple; });
  const a = mount('a', 'one', 'turn', 'doc');
  const duplicate = mount('copy', 'one', 'turn', 'doc');
  const otherTurn = mount('later', 'one', 'later', 'doc');
  const otherSession = mount('other', 'two', 'turn', 'sheet');
  assert.deepEqual(latest, {a:false, copy:false, later:false, other:false});
  const b = mount('b', 'one', 'turn', 'sheet');
  assert.deepEqual(latest, {a:true, copy:true, later:false, other:false, b:true});
  a();
  assert.equal(latest.b, true);
  const c = mount('c', 'one', 'turn', 'slides');
  assert.equal(latest.c, true);
  b();
  assert.equal(latest.copy, true);
  c();
  assert.equal(latest.copy, false);
  assert.equal(latest.a, true); // no updates after unmount
  duplicate();
  otherTurn();
  otherSession();
  const again = mount('again', 'one', 'turn', 'slides');
  assert.equal(latest.again, false);
  again();
});
