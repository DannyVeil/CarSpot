import { readFileSync } from 'node:fs';
import { buildAnalytics } from '../../src/analytics.ts';
const input = JSON.parse(readFileSync(0, 'utf8'));
process.stdout.write(JSON.stringify(buildAnalytics(
  input.spots ?? [], input.days ?? 7, input.now, input.history ?? []
)));
