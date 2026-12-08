// Discord relay between the owner, their team, and the "พ่อใหญ่" session in Claude Desktop.
// The bot never runs work itself (see src/route.js):
//   someone tags the bot   → DM the owner with who/where/what and a jump link
//   owner DMs the bot      → append to พ่อใหญ่'s inbox (a reply to a notification carries its context)
//   พ่อใหญ่ writes outbox  → posted back to the owner (DM, or the channel the command came from)
import fs from 'node:fs';
import path from 'node:path';
import { Client, GatewayIntentBits, Partials } from 'discord.js';
import { config, assertDiscordConfig } from './config.js';
import { chunk } from './text.js';
import { appendInbox, formatOutbox, startOutboxPoller } from './boss.js';
import { routeMessage } from './route.js';

assertDiscordConfig();

const client = new Client({
  intents: [
    GatewayIntentBits.Guilds, GatewayIntentBits.GuildMessages, GatewayIntentBits.MessageContent,
    GatewayIntentBits.DirectMessages,
  ],
  partials: [Partials.Channel, Partials.Message], // DM channels arrive uncached
});

const HELP = [
  '**วิธีใช้** — บอทเป็นตัวรับส่งข้อความ ไม่ทำงานเอง',
  '- มีคนแท็กบอทในเซิร์ฟเวอร์ → บอท DM แจ้งเจ้าของ พร้อมลิงก์ไปที่ข้อความ',
  '- เจ้าของ **reply** DM แจ้งเตือนนั้น = สั่งพ่อใหญ่ (ส่งเรื่องต้นทางไปให้ด้วย)',
  '- เจ้าของพิมพ์ DM หาบอทเฉย ๆ, `!boss <ข้อความ>` หรือแท็กบอทในห้อง = สั่งพ่อใหญ่',
  '- พ่อใหญ่ตอบกลับมาทาง DM (หรือห้องที่สั่งมา)',
].join('\n');

// ---------- attachments (owner's files for พ่อใหญ่) ----------
async function saveAttachments(message) {
  if (!message.attachments.size) return [];
  const dir = path.join(config.dataDir, 'attachments', 'boss');
  fs.mkdirSync(dir, { recursive: true });
  const saved = [];
  for (const a of message.attachments.values()) {
    const file = path.join(dir, `${message.id}-${a.name.replace(/[^\w.\-ก-๙]/g, '_')}`);
    const res = await fetch(a.url);
    if (!res.ok) continue;
    fs.writeFileSync(file, Buffer.from(await res.arrayBuffer()));
    saved.push(file);
  }
  return saved;
}

// ---------- where พ่อใหญ่'s replies go ----------
// By reply_to → the channel the command came from; else BOSS_CHANNEL_ID; else the owner's DM.
const routesFile = path.join(config.dataDir, 'boss-routes.json');
function loadRoutes() {
  try { return JSON.parse(fs.readFileSync(routesFile, 'utf8')); } catch { return { byInboxId: {} }; }
}
function rememberRoute(inboxId, channelId) {
  const r = loadRoutes();
  r.byInboxId[inboxId] = channelId;
  const ids = Object.keys(r.byInboxId);
  for (const id of ids.slice(0, Math.max(0, ids.length - 500))) delete r.byInboxId[id];
  fs.mkdirSync(path.dirname(routesFile), { recursive: true });
  fs.writeFileSync(`${routesFile}.tmp`, JSON.stringify(r));
  fs.renameSync(`${routesFile}.tmp`, routesFile);
}
async function ownerDM() {
  return (await client.users.fetch(config.ownerId)).createDM();
}

function startBossBridge() {
  startOutboxPoller({
    dir: config.bossDir,
    intervalMs: config.bossPollSec * 1000,
    post: async (entry) => {
      const target = (entry.reply_to && loadRoutes().byInboxId[entry.reply_to]) || config.bossChannelId;
      const ch = target ? await client.channels.fetch(target) : await ownerDM();
      const msg = formatOutbox(entry, config.ownerId);
      // Reply to the owner's own message when we know it, so the thread of conversation is visible.
      const replyTo = entry.reply_to && target ? { messageReference: String(entry.reply_to), failIfNotExists: false } : undefined;
      for (const [i, part] of chunk(msg.content).entries()) {
        await ch.send({
          content: part,
          reply: i === 0 ? replyTo : undefined,
          allowedMentions: i === 0 ? msg.allowedMentions : { users: [], repliedUser: false },
        });
      }
    },
  });
  console.log(`boss bridge: ${config.bossDir} every ${config.bossPollSec}s`);
}

// ---------- handlers ----------
const quote = (s) => String(s || '(ไม่มีข้อความ)').split('\n').map((l) => `> ${l}`).join('\n');

async function notifyOwner(message, text) {
  const who = message.member?.displayName || message.author.globalName || message.author.username;
  const files = [...message.attachments.values()].map((a) => `- ${a.name}: ${a.url}`);
  const body = [
    `**${who}** แท็กบอทใน <#${message.channelId}> (${message.guild?.name || ''})`,
    quote(text),
    files.length ? `ไฟล์แนบ:\n${files.join('\n')}` : '',
    message.url,
    '-# reply ข้อความนี้เพื่อสั่งพ่อใหญ่',
  ].filter(Boolean).join('\n');
  const dm = await ownerDM();
  for (const part of chunk(body)) await dm.send({ content: part, allowedMentions: { parse: [] } });
  await message.react('👀').catch(() => {});
}

async function forwardToBoss(message, text) {
  const files = await saveAttachments(message);
  let full = text;
  // A reply to one of our notifications: hand พ่อใหญ่ the original story too.
  if (message.reference?.messageId) {
    const ref = await message.channel.messages.fetch(message.reference.messageId).catch(() => null);
    if (ref?.author?.id === client.user.id) full = `${text}\n\nเรื่องต้นทาง (ข้อความที่เจ้าของตอบกลับ):\n${ref.content}`;
  }
  if (files.length) full += `\n\nไฟล์แนบ (อ่านด้วย Read ได้เลย):\n${files.map((f) => `- ${f}`).join('\n')}`;
  if (!text && !files.length) return void (await message.reply('ใส่ข้อความด้วยคับ'));
  appendInbox(config.bossDir, { id: message.id, from: message.author.id, text: full });
  rememberRoute(message.id, message.channelId);
  await message.react('📨').catch(() => {});
}

client.on('messageCreate', async (message) => {
  try {
    if (message.author.bot) return;
    const isDM = !message.guildId;
    const route = routeMessage(message.content, {
      botId: client.user.id,
      isOwner: message.author.id === config.ownerId,
      isDM,
      mentioned: message.mentions.users.has(client.user.id),
      inScope: message.guildId === config.guildId,
      inBossChannel: Boolean(config.bossChannelId) && message.channelId === config.bossChannelId,
    });
    if (route.kind === 'ignore') return;
    if (route.kind === 'help') return void (await message.reply(HELP));
    if (route.kind === 'notify') return void (await notifyOwner(message, route.text));
    if (route.kind === 'boss') return void (await forwardToBoss(message, route.text));
  } catch (err) {
    console.error('messageCreate failed:', err);
    if (message.author.id === config.ownerId) message.reply(`พังตอนรับข้อความ: ${err.message}`.slice(0, 1900)).catch(() => {});
  }
});

client.once('clientReady', async () => {
  const guild = await client.guilds.fetch(config.guildId).catch(() => null);
  if (!guild) console.error(`GUILD_ID ${config.guildId} is not a server the bot is in`);
  console.log(`logged in as ${client.user.tag}; server ${guild?.name || config.guildId}; relay only`);
  startBossBridge();
});

for (const sig of ['SIGINT', 'SIGTERM']) {
  process.on(sig, () => client.destroy().finally(() => process.exit(0)));
}

client.login(config.discordToken);
