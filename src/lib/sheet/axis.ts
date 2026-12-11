/** Positions along one axis with a few lines of non-default size, found by binary search. */
export interface AxisLayout {
  size(index: number): number;
  /** Distance from the start of the sheet to the start of a line. */
  offset(index: number): number;
  /** Line under a position, within `0 … count - 1`. */
  indexAt(position: number, count: number): number;
}

export function axisLayout(def: number, sizes: Record<number, number> = {}): AxisLayout {
  const lines = Object.keys(sizes)
    .map(Number)
    .sort((a, b) => a - b);
  // extra[i]: how far the first i resized lines push later ones.
  const extra = [0];
  for (const line of lines) extra.push(extra[extra.length - 1]! + sizes[line]! - def);

  const offset = (index: number): number => {
    let lo = 0;
    let hi = lines.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (lines[mid]! < index) lo = mid + 1;
      else hi = mid;
    }
    return index * def + extra[lo]!;
  };

  return {
    size: (index) => sizes[index] ?? def,
    offset,
    indexAt(position, count) {
      let lo = 0;
      let hi = Math.max(0, count - 1);
      while (lo < hi) {
        const mid = (lo + hi + 1) >> 1;
        if (offset(mid) <= position) lo = mid;
        else hi = mid - 1;
      }
      return lo;
    },
  };
}
