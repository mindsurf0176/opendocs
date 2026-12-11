import { describe, expect, it } from 'vitest';
import { normalizeRhwpPageText, sanitizeAndScopeRhwpSvg } from '../rhwpRenderer';

describe('rhwpRenderer helpers', () => {
  it('scopes internal SVG clipPath/gradient IDs per page and strips unsafe scripts/handlers', () => {
    const rawSvg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink">
      <defs>
        <clipPath id="body-clip-3"><rect x="0" y="0" width="100" height="100"/></clipPath>
        <linearGradient id="grad-1"><stop offset="0%" stop-color="#fff"/></linearGradient>
      </defs>
      <script>alert(1)</script>
      <foreignObject><div onclick="evil()">hi</div></foreignObject>
      <g clip-path="url(#body-clip-3)" onclick="steal()">
        <rect fill="url(#grad-1)" width="50" height="50"/>
        <use xlink:href="#grad-1" href="#body-clip-3"/>
        <a href="javascript:alert(2)"><text x="10" y="20">한글</text></a>
        <image xlink:href="data:image/png;base64,AAAA" width="10" height="10"/>
      </g>
    </svg>`;

    const p0 = sanitizeAndScopeRhwpSvg(rawSvg, 'rhwp-1-p0-');
    const p1 = sanitizeAndScopeRhwpSvg(rawSvg, 'rhwp-1-p1-');

    expect(p0).not.toContain('<script');
    expect(p0).not.toContain('<foreignObject');
    expect(p0).not.toContain('onclick=');
    expect(p0).not.toContain('javascript:');
    expect(p0).toContain('xlink:href="data:image/png;base64,AAAA"');

    expect(p0).toContain('id="rhwp-1-p0-body-clip-3"');
    expect(p0).toContain('clip-path="url(#rhwp-1-p0-body-clip-3)"');
    expect(p0).toContain('fill="url(#rhwp-1-p0-grad-1)"');
    expect(p0).toContain('xlink:href="#rhwp-1-p0-grad-1"');
    expect(p0).toContain('href="#rhwp-1-p0-body-clip-3"');

    expect(p1).toContain('id="rhwp-1-p1-body-clip-3"');
    expect(p1).toContain('clip-path="url(#rhwp-1-p1-body-clip-3)"');
    expect(p1).not.toContain('rhwp-1-p0-');
  });

  it('unwraps JSON-quoted page text returned by @rhwp/core while preserving plain strings', () => {
    expect(normalizeRhwpPageText('"업무 협조\\r\\n요청서"')).toBe('업무 협조\r\n요청서');
    expect(normalizeRhwpPageText('일반 텍스트')).toBe('일반 텍스트');
    expect(normalizeRhwpPageText('')).toBe('');
  });
});
