import { renderToString } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';
import { OfficeLayoutView } from '../../components/OfficeLayoutView';

// This application uses a client-only font store. Keep the initial-render
// regression independent of that store's unsupported SSR subscription.
vi.mock('../../hooks/useDocumentFonts', () => ({ useDocumentFonts: () => [] }));

describe('office blank measurement startup', () => {
  it.each(['docx', 'pptx'] as const)('renders %s before a source or measurement status exists', format => {
    const html = renderToString(<OfficeLayoutView format={format} bytes={new Uint8Array()} dirty={false} onSwitchToEdit={() => {}} />);
    expect(html).toContain(`${format}-layout-view`);
    expect(html).not.toContain('docx-blank-status');
  });
});
