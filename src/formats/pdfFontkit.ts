import fontkit, { type Subset } from '@pdf-lib/fontkit';

// In @pdf-lib/fontkit 1.1.1 the TrueType subset encoder concatenates glyphs
// without padding. A short 'loca' table stores offsets in 2-byte words, so an
// odd-length glyph corrupts it and all subsequent outlines in some readers.
// Keep this workaround local to each PDF font. Do not change the original
// bytes, global fontkit prototypes, or CFF subsets.
interface TrueTypeSubset extends Subset {
  _addGlyph(id: number): number;
  glyf: Uint8Array[];
  offset: number;
}

export const pdfFontkit = {
  create(data: Uint8Array) {
    const font = fontkit.create(data);
    const create = font.createSubset.bind(font);
    font.createSubset = () => {
      const subset = create() as TrueTypeSubset;
      const add = subset._addGlyph;
      if (typeof add !== 'function') return subset;
      subset._addGlyph = (id) => {
        const index = add.call(subset, id);
        const glyph = subset.glyf[index];
        if (glyph.length % 2) {
          // fontkit's stream requires its own browser-compatible Buffer.
          const bytes = (glyph.constructor as typeof Buffer).alloc(glyph.length + 1);
          bytes.set(glyph);
          subset.glyf[index] = bytes;
          subset.offset++;
        }
        return index;
      };
      return subset;
    };
    return font;
  },
};
