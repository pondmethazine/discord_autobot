import { test } from 'node:test';
import assert from 'node:assert/strict';
import { routeMessage, stripMention } from '../src/route.js';

const BOT = '999';
const r = (content, opts = {}) => routeMessage(content, { botId: BOT, ...opts, where: { inScope: true, ...opts.where } });

test('outside the server nothing happens', () => {
  assert.equal(routeMessage(`<@${BOT}> ทำงาน`, { botId: BOT, mentioned: true, where: { inScope: false } }).kind, 'ignore');
});

test('team channels: plain chat is ignored, a mention starts a task', () => {
  assert.equal(r('คุยกับทีมเฉย ๆ').kind, 'ignore');
  assert.deepEqual(r(`<@${BOT}> tttc-lcmd: แก้บั๊ก`, { mentioned: true }), { kind: 'new', text: 'tttc-lcmd: แก้บั๊ก' });
  assert.deepEqual(r(`ช่วยดูหน่อย <@!${BOT}>`, { mentioned: true }), { kind: 'new', text: 'ช่วยดูหน่อย' });
  assert.deepEqual(r(`<@${BOT}>`, { mentioned: true }), { kind: 'command', text: '!help' });
  assert.equal(r(`<@${BOT}>`, { mentioned: true, hasFiles: true }).kind, 'new');
});

test('commands and !boss work in any channel without a mention', () => {
  assert.deepEqual(r('!status'), { kind: 'command', text: '!status' });
  assert.deepEqual(r('!boss เช็คเครื่อง'), { kind: 'boss', text: 'เช็คเครื่อง' });
  assert.deepEqual(r(`<@${BOT}> !boss เช็คเครื่อง`, { mentioned: true }), { kind: 'boss', text: 'เช็คเครื่อง' });
  assert.equal(r('!unknown').kind, 'ignore');
});

test('bot task threads continue without a mention; home channel keeps every message', () => {
  assert.deepEqual(r('ทำต่อ', { where: { inTaskThread: true } }), { kind: 'continue', text: 'ทำต่อ' });
  assert.deepEqual(r('!stop', { where: { inTaskThread: true } }), { kind: 'command', text: '!stop' });
  assert.deepEqual(r('งานใหม่', { where: { inHome: true } }), { kind: 'new', text: 'งานใหม่' });
});

test('boss channel: every message goes to พ่อใหญ่', () => {
  assert.deepEqual(r('สรุปวันนี้', { where: { inBossChannel: true } }), { kind: 'boss', text: 'สรุปวันนี้' });
  assert.equal(r('!help', { where: { inBossChannel: true } }).kind, 'command');
});

test('stripMention', () => {
  assert.equal(stripMention(`<@${BOT}>  a <@!${BOT}> b`, BOT), 'a b');
});
