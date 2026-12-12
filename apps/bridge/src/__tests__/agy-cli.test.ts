import { describe, expect, it } from 'vitest';
import {
  parseAgyConversationsOutput,
  parseAgyModelsOutput,
  parseAgyUsageOutput,
} from '../agy-cli.js';

describe('agy CLI output parsers', () => {
  it('parses tab-separated models output', () => {
    const raw = [
      'Fetching available models...',
      'gemini-4-neon-high\tGemini 4 Neon (High)',
      'gemini-4-carbon-medium\tGemini 4 Carbon (Medium)',
    ].join('\n');

    const models = parseAgyModelsOutput(raw);
    expect(models).toEqual([
      { modelId: 'gemini-4-neon-high', name: 'Gemini 4 Neon (High)' },
      { modelId: 'gemini-4-carbon-medium', name: 'Gemini 4 Carbon (Medium)' },
    ]);
  });

  it('parses agy usage --json output', () => {
    const sample = JSON.stringify({
      status: 'SUCCESS',
      response: 'Gemini Models\tWeekly Limit Remaining\t84%',
      command: {
        name: 'usage',
        data: {
          groups: [
            {
              name: 'Gemini Models',
              buckets: [
                {
                  id: 'gemini-weekly',
                  name: 'Weekly Limit Remaining',
                  window: 'weekly',
                  remaining_fraction: 0.84,
                  reset_time: '2026-12-13T23:43:22Z',
                },
              ],
            },
          ],
        },
      },
    });

    const parsed = parseAgyUsageOutput(sample);
    expect(parsed.status).toBe('SUCCESS');
    expect(parsed.groups).toHaveLength(1);
    expect(parsed.groups[0].buckets[0].remainingFraction).toBe(0.84);
  });

  it('parses conversations list lines', () => {
    const raw = [
      'ID\tTITLE\tAGE\tSIZE',
      '---',
      'conv-123\tReview Kontrak\t2h ago\t12 KB',
    ].join('\n');

    const list = parseAgyConversationsOutput(raw);
    expect(list).toEqual([
      {
        id: 'conv-123',
        title: 'Review Kontrak',
        updatedAt: '2h ago',
        sizeLabel: '12 KB',
      },
    ]);
  });
});
