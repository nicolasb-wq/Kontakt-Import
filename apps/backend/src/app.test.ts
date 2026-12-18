import { describe, expect, it } from 'vitest';
import { extractContactsFromText } from './aiExtractor.js';

describe('backend AI extractor heuristic fallback', () => {
  it('falls back to local heuristic extraction when no AI_API_KEY is configured', async () => {
    const sample = `
      Thomas Klein
      Geschäftsführer
      Klein Consulting GmbH
      Tel: +49 30 5551234
      thomas.klein@klein-consulting.de
    `;

    const res = await extractContactsFromText(sample, 'signatur.txt', {
      apiKey: undefined,
      baseUrl: 'https://api.openai.com/v1',
      model: 'gpt-4o-mini',
    });

    expect(res.mode).toBe('heuristic');
    expect(res.contacts).toHaveLength(1);
    expect(res.contacts[0].firstName).toBe('Thomas');
    expect(res.contacts[0].lastName).toBe('Klein');
    expect(res.contacts[0].company).toBe('Klein Consulting GmbH');
  });
});
