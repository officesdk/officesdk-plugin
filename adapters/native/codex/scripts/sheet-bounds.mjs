// The upstream Sheet distribution generates these five binary searches from fixed
// operators at startup. Package the same algorithms as ordinary JS for MCP Apps.
export function bounds(module) {
  const build =
    (test, last, exact = false) =>
    (array, target, cmpOrLow, lowOrHigh, maybeHigh) => {
      const length = array.shape ? array.shape[0] : array.length;
      const compare = typeof cmpOrLow === 'function' ? cmpOrLow : null;
      const lower = compare ? lowOrHigh : cmpOrLow;
      const upper = compare ? maybeHigh : lowOrHigh;
      let lo = lower === undefined ? 0 : lower | 0;
      let hi = upper === undefined ? length - 1 : upper | 0;
      let answer = last ? lo - 1 : hi + 1;
      while (lo <= hi) {
        const m = (lo + hi) >>> 1;
        const item = array.shape ? array.get(m) : array[m];
        const x = compare ? compare(item, target) : item;
        const y = compare ? 0 : target;
        if (exact && x === y) return m;
        if (test(x, y)) {
          answer = m;
          if (last) lo = m + 1;
          else hi = m - 1;
        } else if (last) hi = m - 1;
        else lo = m + 1;
      }
      return exact ? -1 : answer;
    };
  module.exports = {
    ge: build((x, y) => x >= y, false),
    gt: build((x, y) => x > y, false),
    lt: build((x, y) => x < y, true),
    le: build((x, y) => x <= y, true),
    eq: build((x, y) => x <= y, true, true),
  };
}
