// Ті самі тести сервера, але на перехідниках Cloudflare (cloud/src/gas.js): node tools/test-cloud.mjs → ALL GOOD
import { makeGlobals } from '../cloud/src/gas.js';
globalThis.__CLOUD = { makeGlobals };
await import('./test-gs.js');
