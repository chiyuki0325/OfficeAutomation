/**
 * Manages opened document references.
 * Documents are keyed by a human-readable name (typically filename without extension).
 */
class DocumentManager {
  private docs = new Map<string, any>();

  add(name: string, doc: any): void {
    this.docs.set(name, doc);
  }

  get(name: string): any | undefined {
    return this.docs.get(name);
  }

  has(name: string): boolean {
    return this.docs.has(name);
  }

  list(): string[] {
    return [...this.docs.keys()];
  }

  remove(name: string): boolean {
    return this.docs.delete(name);
  }
}

export const documentManager = new DocumentManager();
