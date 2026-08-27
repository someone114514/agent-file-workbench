import { describe, expect, it } from 'vitest';
import { detectFileKind, formatBytes } from '../lib/types';

describe('file routing', () => {
  it.each([
    ['brief.docx', 'docx'], ['appendix.pdf', 'pdf'], ['data.csv', 'table'],
    ['trend.webp', 'image'], ['notes.md', 'text'], ['deck.pptx', 'pptx'], ['call.wav', 'media'],
  ])('routes %s to %s', (name, expected) => {
    expect(detectFileKind(name)).toBe(expected);
  });

  it('uses MIME at the system boundary when an extension is absent', () => {
    expect(detectFileKind('clipboard', 'image/png')).toBe('image');
    expect(detectFileKind('recording', 'audio/wav')).toBe('media');
  });

  it('formats compact byte labels', () => {
    expect(formatBytes(900)).toBe('900 B');
    expect(formatBytes(2048)).toBe('2 KB');
    expect(formatBytes(1572864)).toBe('1.5 MB');
  });
});
