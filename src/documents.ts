import { ReadWindow } from "./read-window.js";

interface UndoEntry {
  intent: string;
  timestamp: number;
}

interface DocumentEntry {
  name: string;
  doc: any;
  readWindow: ReadWindow;
  bench: Record<string, any>;
  undoStack: UndoEntry[];
  redoStack: UndoEntry[];
  lock: boolean;
}

/**
 * Manages opened document references.
 * Documents are keyed by a generated ID (from generateDocId).
 */
class DocumentManager {
  private docs = new Map<string, DocumentEntry>();

  add(id: string, name: string, doc: any): void {
    this.docs.set(id, {
      name,
      doc,
      readWindow: new ReadWindow(),
      bench: {},
      undoStack: [],
      redoStack: [],
      lock: false,
    });
  }

  get(id: string): any | undefined {
    return this.docs.get(id)?.doc;
  }

  getName(id: string): string | undefined {
    return this.docs.get(id)?.name;
  }

  getReadWindow(id: string): ReadWindow | undefined {
    return this.docs.get(id)?.readWindow;
  }

  getBench(id: string): Record<string, any> | undefined {
    return this.docs.get(id)?.bench;
  }

  isLocked(id: string): boolean {
    return this.docs.get(id)?.lock ?? false;
  }

  lock(id: string): boolean {
    const entry = this.docs.get(id);
    if (!entry || entry.lock) return false;
    entry.lock = true;
    return true;
  }

  unlock(id: string): void {
    const entry = this.docs.get(id);
    if (entry) entry.lock = false;
  }

  pushUndo(id: string, intent: string): void {
    const entry = this.docs.get(id);
    if (entry) {
      entry.undoStack.push({ intent, timestamp: Date.now() });
      entry.redoStack.length = 0; // clear redo on new action
    }
  }

  popUndo(id: string): UndoEntry | undefined {
    return this.docs.get(id)?.undoStack.pop();
  }

  pushRedo(id: string, entry: UndoEntry): void {
    this.docs.get(id)?.redoStack.push(entry);
  }

  popRedo(id: string): UndoEntry | undefined {
    return this.docs.get(id)?.redoStack.pop();
  }

  getUndoStack(id: string): UndoEntry[] {
    return this.docs.get(id)?.undoStack ?? [];
  }

  getRedoStack(id: string): UndoEntry[] {
    return this.docs.get(id)?.redoStack ?? [];
  }

  has(id: string): boolean {
    return this.docs.has(id);
  }

  list(): Array<{ id: string; name: string }> {
    return [...this.docs.entries()].map(([id, { name }]) => ({ id, name }));
  }

  remove(id: string): boolean {
    return this.docs.delete(id);
  }
}

export const documentManager = new DocumentManager();
