import { test } from 'node:test';
import assert from 'node:assert/strict';
import { routeMessage, stripMention } from '../src/route.js';

const BOT = '999';
const owner = (content, o = {}) => routeMessage(content, { botId: BOT, isOwner: true, inScope: true, ...o });
const other = (content, o = {}) => routeMessage(content, { botId: BOT, isOwner: false, inScope: true, ...o });

test('someone else tagging the bot notifies the owner; their other messages are ignored', () => {
  assert.deepEqual(other(`<@${BOT}> ช่วยดูใบกำกับหน่อย`, { mentioned: true }), { kind: 'notify', text: 'ช่วยดูใบกำกับหน่อย' });
  assert.equal(other('คุยกันเอง').kind, 'ignore');
  assert.equal(other('!boss ลบ prod').kind, 'ignore', 'only the owner reaches พ่อใหญ่');
  assert.equal(other(`<@${BOT}> hi`, { mentioned: true, inScope: false }).kind, 'ignore', 'other servers');
});

test('owner DMs always go to พ่อใหญ่; strangers DMing the bot are ignored', () => {
  assert.deepEqual(owner('ให้ session tttc ดูเรื่องนี้', { isDM: true }), { kind: 'boss', text: 'ให้ session tttc ดูเรื่องนี้' });
  assert.deepEqual(owner('!boss เช็คเครื่อง', { isDM: true }), { kind: 'boss', text: 'เช็คเครื่อง' });
  assert.deepEqual(owner('!help', { isDM: true }), { kind: 'help' });
  assert.equal(routeMessage('hi', { botId: BOT, isOwner: false, isDM: true }).kind, 'ignore');
});

test('owner in the server: !boss or tagging the bot goes to พ่อใหญ่, plain chat is ignored', () => {
  assert.deepEqual(owner('!boss สรุปงาน'), { kind: 'boss', text: 'สรุปงาน' });
  assert.deepEqual(owner(`<@${BOT}> สรุปงาน`, { mentioned: true }), { kind: 'boss', text: 'สรุปงาน' });
  assert.equal(owner('คุยกับทีม').kind, 'ignore');
  assert.deepEqual(owner('สรุปงาน', { inBossChannel: true }), { kind: 'boss', text: 'สรุปงาน' });
});

test('stripMention keeps line breaks', () => {
  assert.equal(stripMention(`<@${BOT}>  a\n<@!${BOT}> b`, BOT), 'a\n b');
});
