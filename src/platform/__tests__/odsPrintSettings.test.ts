import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readOdsPrintSettings } from '../odsPrintSettings';

describe('readOdsPrintSettings', () => {
  it('parses page layout margins, orientation, centering, gridlines, and print ranges from ODS', async () => {
    const zip = new JSZip();
    zip.file(
      'styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <office:document-styles
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <office:automatic-styles>
          <style:page-layout style:name="Mpm1">
            <style:page-layout-properties
              fo:page-width="29.7cm"
              fo:page-height="21cm"
              fo:margin-left="2.54cm"
              fo:margin-right="25.4mm"
              fo:margin-top="1in"
              fo:margin-bottom="36pt"
              style:print-orientation="landscape"
              style:print="grid"
              style:table-centering="both"
              style:print-page-order="ltr"
              style:scale-to-X="1"
              style:scale-to-Y="2" />
          </style:page-layout>
        </office:automatic-styles>
        <office:master-styles>
          <style:master-page style:name="Default" style:page-layout-name="Mpm1" />
        </office:master-styles>
      </office:document-styles>`,
    );
    zip.file(
      'content.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
      <office:document-content
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
        <office:automatic-styles>
          <style:style style:name="ta1" style:family="table" style:master-page-name="Default" />
        </office:automatic-styles>
        <office:body>
          <office:spreadsheet>
            <table:table
              table:name="Summary Sheet"
              table:style-name="ta1"
              table:print-ranges="'Summary Sheet'.A1:'Summary Sheet'.D10 'Summary Sheet'.F1:F5" />
            <table:table
              table:name="HiddenPrint"
              table:style-name="ta1"
              table:print="false" />
          </office:spreadsheet>
        </office:body>
      </office:document-content>`,
    );

    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const settings = await readOdsPrintSettings(bytes, ['Summary Sheet', 'HiddenPrint']);

    const summary = settings.get('Summary Sheet');
    expect(summary).toBeDefined();
    expect(summary?.area).toBe('A1:D10,F1:F5');
    expect(summary?.setup.orientation).toBe('landscape');
    expect(summary?.setup.pageOrder).toBe('overThenDown');
    expect(summary?.setup.fitToWidth).toBe('1');
    expect(summary?.setup.fitToHeight).toBe('2');
    expect(summary?.fitToPage).toBe(true);
    expect(summary?.margins).toEqual({ left: '1', right: '1', top: '1', bottom: '0.5' });
    expect(summary?.options).toEqual({
      gridLines: 'true',
      horizontalCentered: 'true',
      verticalCentered: 'true',
    });
    expect(summary?.skip).toBe(false);

    const hidden = settings.get('HiddenPrint');
    expect(hidden?.skip).toBe(true);
  });
});
