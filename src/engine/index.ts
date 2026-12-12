/**
 * OpenDocs Unified Layout & Editing Engine
 *
 * Single-coordinate-system WYSIWYG core inspired by:
 * - Forevka/canvas-word (deterministic canvas layout, pagination & IME proxy)
 * - @rhwp/editor (Hangul document editing)
 * - dream-num/univer (Canvas spreadsheet culling & coordinate system)
 * - @pptx-editor.dev/core (Vector slide layout, snap guides & live wrap)
 * - genspark-ai/genoffice (Apache-2.0 byte-preserving block-level dirty patching)
 */

export * from './types';
export * from './core';
export * from './canvas';
export * from './sheet';
export * from './slide';
export * from './adapters';

/**
 * Tracks modified block IDs so format serializers can splice only dirty blocks
 * back into the original ZIP/XML package without rebuilding untouched content.
 */
export interface DirtyBlockTracker {
  markDirty(blockId: string): void;
  markMany(blockIds: Iterable<string>): void;
  isDirty(blockId: string): boolean;
  getDirtyIds(): string[];
  hasChanges(): boolean;
  clear(): void;
}

export function createDirtyBlockTracker(): DirtyBlockTracker {
  const dirty = new Set<string>();
  return {
    markDirty(blockId: string) {
      dirty.add(blockId);
    },
    markMany(blockIds: Iterable<string>) {
      for (const id of blockIds) dirty.add(id);
    },
    isDirty(blockId: string) {
      return dirty.has(blockId);
    },
    getDirtyIds() {
      return Array.from(dirty);
    },
    hasChanges() {
      return dirty.size > 0;
    },
    clear() {
      dirty.clear();
    },
  };
}
