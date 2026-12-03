// Seeded random number generator.
//
// shop.py uses Python's global `random` module. Here every engine function takes an `Rng`
// explicitly, so a shop can be reproduced from its seed (handy for tests, bug reports and
// share links). The sequence differs from Python's Mersenne Twister — we validate that the
// *distributions* match, not the exact numbers (checked when the engine was ported).

export interface Rng {
  /** Float in [0, 1). Python: random.random() */
  random(): number
  /** Integer in [lo, hi], both inclusive. Python: random.randint(lo, hi) */
  int(lo: number, hi: number): number
  /** Float in [lo, hi]. Python: random.uniform(lo, hi) */
  uniform(lo: number, hi: number): number
  /** One element, uniformly. Python: random.choice(seq) — throws on an empty array, like Python. */
  choice<T>(arr: readonly T[]): T
  /** k distinct elements in random order. Python: random.sample(seq, k) */
  sample<T>(arr: readonly T[], k: number): T[]
  /** The seed this generator started from. */
  readonly seed: number
}

/** sfc32: small, fast, well-tested 32-bit generator (passes PractRand). */
function sfc32(a: number, b: number, c: number, d: number): () => number {
  return () => {
    a |= 0
    b |= 0
    c |= 0
    d |= 0
    const t = (((a + b) | 0) + d) | 0
    d = (d + 1) | 0
    a = b ^ (b >>> 9)
    b = (c + (c << 3)) | 0
    c = (c << 21) | (c >>> 11)
    c = (c + t) | 0
    return (t >>> 0) / 4294967296
  }
}

/** splitmix32: turns one 32-bit seed into well-mixed state words for sfc32. */
function splitmix32(seed: number): () => number {
  let s = seed >>> 0
  return () => {
    s = (s + 0x9e3779b9) | 0
    let z = s
    z = Math.imul(z ^ (z >>> 16), 0x85ebca6b)
    z = Math.imul(z ^ (z >>> 13), 0xc2b2ae35)
    return (z ^ (z >>> 16)) >>> 0
  }
}

/** A random 32-bit seed from the platform's crypto source. */
export function randomSeed(): number {
  return crypto.getRandomValues(new Uint32Array(1))[0]
}

export function createRng(seed: number = randomSeed()): Rng {
  const mix = splitmix32(seed)
  const next = sfc32(mix(), mix(), mix(), mix())
  for (let i = 0; i < 12; i++) next() // warm up

  const rng: Rng = {
    seed: seed >>> 0,
    random: next,
    int(lo, hi) {
      return lo + Math.floor(next() * (hi - lo + 1))
    },
    uniform(lo, hi) {
      return lo + (hi - lo) * next()
    },
    choice(arr) {
      if (arr.length === 0) throw new RangeError('Cannot choose from an empty sequence')
      return arr[Math.floor(next() * arr.length)]
    },
    sample(arr, k) {
      if (k < 0 || k > arr.length) throw new RangeError('Sample larger than population or is negative')
      // Partial Fisher–Yates on a copy: the first k slots end up as a uniform random sample.
      const copy = arr.slice()
      for (let i = 0; i < k; i++) {
        const j = i + Math.floor(next() * (copy.length - i))
        ;[copy[i], copy[j]] = [copy[j], copy[i]]
      }
      return copy.slice(0, k)
    },
  }
  return rng
}
