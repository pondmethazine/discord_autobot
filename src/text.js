// Discord caps messages at 2000 chars. Split on line boundaries, and keep ``` fences balanced.
export function chunk(text, max = 1900) {
  const out = [];
  let cur = '';
  let inFence = false;
  for (const line of String(text).split('\n')) {
    const pieces = line.length > max ? line.match(new RegExp(`.{1,${max}}`, 'gs')) : [line];
    for (const piece of pieces) {
      if (cur.length + piece.length + 1 > max) {
        out.push(inFence ? `${cur}\n\`\`\`` : cur);
        cur = inFence ? '```\n' : '';
      }
      cur += (cur && !cur.endsWith('\n') ? '\n' : '') + piece;
      if (/^```/.test(piece.trim())) inFence = !inFence;
    }
  }
  if (cur.trim()) out.push(cur);
  return out.length ? out : [''];
}
