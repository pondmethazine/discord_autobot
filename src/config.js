import 'dotenv/config';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function num(name, fallback) {
  const v = process.env[name];
  if (v === undefined || v === '') return fallback;
  const n = Number(v);
  if (!Number.isFinite(n)) throw new Error(`${name} must be a number, got "${v}"`);
  return n;
}

export const config = {
  root: ROOT,

  // TODO[human]: create a NEW bot in https://discord.com/developers/applications
  //   → Bot → Reset Token → copy into .env as DISCORD_TOKEN=...
  //   → Bot → enable "Message Content Intent"
  //   → OAuth2 → URL Generator: scopes "bot", permissions: View Channels, Send Messages,
  //     Create Public Threads, Send Messages in Threads, Read Message History,
  //     Attach Files, Add Reactions, Manage Threads → open the URL and invite it to your private server.
  discordToken: process.env.DISCORD_TOKEN || '',

  // TODO[human]: Discord → Settings → Advanced → Developer Mode on, then
  //   right-click yourself → Copy User ID → OWNER_ID=...
  ownerId: process.env.OWNER_ID || '',
  // The server the bot watches: anyone tagging the bot there is relayed to the owner by DM.
  // TODO[human]: right-click the server icon → Copy Server ID → GUILD_ID=...
  guildId: process.env.GUILD_ID || '',

  dataDir: process.env.DATA_DIR || path.join(ROOT, 'data'),

  // File bridge to the "พ่อใหญ่" session in Claude Desktop (format: $BOSS_DIR/README.md).
  bossDir: process.env.BOSS_DIR || path.join(os.homedir(), '.claude', 'boss'),
  // Optional channel where every owner message goes to พ่อใหญ่ (no `!boss` needed); replies without a
  // known origin land there too. Empty = they go to the owner's DM.
  bossChannelId: process.env.BOSS_CHANNEL_ID || '',
  bossPollSec: num('BOSS_POLL_SEC', 20),
};

export function assertDiscordConfig() {
  const missing = ['discordToken', 'ownerId', 'guildId'].filter((k) => !config[k]);
  if (missing.length) {
    const env = { discordToken: 'DISCORD_TOKEN', ownerId: 'OWNER_ID', guildId: 'GUILD_ID' };
    throw new Error(`Missing in .env: ${missing.map((k) => env[k]).join(', ')} (see .env.example)`);
  }
}
