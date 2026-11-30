import { readFileSync, writeFileSync } from 'node:fs';
const read = file => readFileSync(new URL(file, import.meta.url), 'utf8');
writeFileSync(new URL('index.html', import.meta.url), read('template.html')
  .replace('/* QUEUE_SOURCE */', () => read('queue.mjs').replace(/^export /gm, '')));
