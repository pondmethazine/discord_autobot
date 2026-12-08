// Decides what a Discord message means. The bot is a relay, it never runs work itself:
//   - anyone else @mentioning the bot in the server → notify the owner by DM
//   - the owner's DMs, `!boss <text>`, or the owner @mentioning the bot → a command for พ่อใหญ่
// Everything else is ignored, so team chat in shared channels is untouched.
import { parseBossCommand } from './boss.js';

export function stripMention(content, botId) {
  return String(content || '').replace(new RegExp(`<@!?${botId}>`, 'g'), ' ').replace(/[ \t]+/g, ' ').trim();
}

// Returns { kind: 'ignore' | 'help' | 'notify' | 'boss', text }.
export function routeMessage(content, { botId, isOwner, isDM = false, mentioned = false, inScope = false, inBossChannel = false }) {
  const raw = String(content || '').trim();
  const text = mentioned ? stripMention(raw, botId) : raw;

  if (isDM) {
    if (!isOwner) return { kind: 'ignore' };
    if (text === '!help') return { kind: 'help' };
    const boss = parseBossCommand(text);
    return { kind: 'boss', text: boss ?? text };
  }
  if (!inScope) return { kind: 'ignore' };
  if (!isOwner) return mentioned ? { kind: 'notify', text } : { kind: 'ignore' };

  if (text === '!help') return { kind: 'help' };
  const boss = parseBossCommand(text, { inBossChannel });
  if (boss !== null) return { kind: 'boss', text: boss };
  if (mentioned) return { kind: 'boss', text };
  return { kind: 'ignore' };
}
