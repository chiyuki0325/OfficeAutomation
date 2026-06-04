/**
 * Tracks which paragraph indices have been read for a document.
 * Uses a sorted array + binary search for efficient operations.
 */
export class ReadWindow {
  private indices: number[] = [];

  /**
   * Add multiple indices (from a ReadPage result).
   * Inserts in sorted order.
   */
  addBatch(newIndices: number[]): void {
    for (const idx of newIndices) {
      const pos = this.binarySearch(idx);
      if (pos < 0) {
        this.indices.splice(~pos, 0, idx);
      }
    }
  }

  /**
   * Check if an index has been read. O(log n)
   */
  has(index: number): boolean {
    return this.binarySearch(index) >= 0;
  }

  /**
   * Invalidate: remove index and all indices >= it. O(1) truncation.
   * Returns the number of removed indices.
   */
  invalidate(fromIndex: number): number {
    const pos = this.binarySearch(fromIndex);
    const insertPos = pos < 0 ? ~pos : pos;
    const removed = this.indices.length - insertPos;
    this.indices.length = insertPos;
    return removed;
  }

  /**
   * List all read indices.
   */
  list(): number[] {
    return [...this.indices];
  }

  /**
   * Count of read indices.
   */
  get size(): number {
    return this.indices.length;
  }

  /**
   * Binary search. Returns index if found, or ~insertionPoint if not.
   */
  private binarySearch(target: number): number {
    let lo = 0;
    let hi = this.indices.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >>> 1;
      if (this.indices[mid] < target) lo = mid + 1;
      else if (this.indices[mid] > target) hi = mid - 1;
      else return mid;
    }
    return ~lo;
  }
}
