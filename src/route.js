// Decides what an owner message means. The bot lives in every channel of GUILD_ID, but those are
// mostly team channels where the owner also just talks, so a channel message only becomes a task
// when it @mentions the bot. Inside a thread the bot already owns, every message continues the task.
// HOME_CHANNEL_ID (optional) keeps the old "every message is a task" behaviour.
import { parseBossCommand } from './boss.js';

const COMMANDS = new Set(['!help', '!status', '!repos', '!stop', '!close']);

export function stripMention(content, botId) {
  return String(content || '').replace(new RegExp(`<@!?${botId}>`, 'g'), ' ').replace(/\s+/g, ' ').trim();
}

// where: { inScope, inHome, inBossChannel, inTaskThread }; mentioned: the bot was @mentioned.
// Returns { kind: 'ignore' | 'command' | 'boss' | 'new' | 'continue', text }.
export function routeMessage(content, { botId, mentioned = false, hasFiles = false, where }) {
  const { inScope, inHome = false, inBossChannel = false, inTaskThread = false } = where;
  if (!inScope) return { kind: 'ignore' };
  const raw = String(content || '').trim();
  const text = mentioned ? stripMention(raw, botId) : raw;

  const boss = parseBossCommand(text, { inBossChannel });
  if (boss !== null) return { kind: 'boss', text: boss };
  if (COMMANDS.has(text)) return { kind: 'command', text };
  if (inBossChannel) return { kind: 'ignore' };

  if (inTaskThread) return { kind: 'continue', text };
  if (inHome || mentioned) {
    if (!text && !hasFiles) return { kind: 'command', text: '!help' };
    return { kind: 'new', text };
  }
  return { kind: 'ignore' };
}
