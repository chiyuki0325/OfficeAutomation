import { ReadWindow } from "./read-window.js";

interface DocumentEntry {
  name: string;
  doc: any;
  readWindow: ReadWindow;
  bench: Record<string, any>;
}

/**
 * Manages opened document references.
 * Documents are keyed by a generated ID (from generateDocId).
 * Each document has an associated ReadWindow and bench object.
 */
class DocumentManager {
  private docs = new Map<string, DocumentEntry>();

  add(id: string, name: string, doc: any): void {
    this.docs.set(id, { name, doc, readWindow: new ReadWindow(), bench: {} });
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
