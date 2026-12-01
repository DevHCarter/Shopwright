// Shop name and shopkeeper generators, ported from shop.py.

import type { Rng } from './rng.ts'
import {
  NAME_PATTERNS,
  SHOPKEEPER_FIRST_NAMES,
  SHOPKEEPER_POOLS,
  SHOPKEEPER_SURNAMES,
  SHOP_NAME_PARTS,
} from './tables.ts'

/** e.g. "The Bubbling Cauldron", "Aldric's Elixirs", "The Quill & Candle". */
export function generateShopName(shopType: string, rng: Rng): string {
  const parts = SHOP_NAME_PARTS[shopType]
  if (!parts) return `The ${shopType} Shop`

  // Same draw order as shop.py
  const pattern = rng.choice(NAME_PATTERNS)
  const adj = rng.choice(parts.adjectives)
  const noun = rng.choice(parts.nouns)
  const trade = rng.choice(parts.trade_words)
  const npc = rng.choice(parts.npc_names)
  const allNouns = [...parts.nouns, ...parts.second_nouns]
  const n1 = rng.choice(allNouns)
  const others = allNouns.filter((n) => n !== n1)
  const n2 = rng.choice(others.length ? others : allNouns)

  switch (pattern) {
    case 'the_adj_noun':
      return `The ${adj} ${noun}`
    case 'name_noun':
      return `${npc}'s ${noun}`
    case 'the_noun_and_noun':
      return `The ${n1} & ${n2}`
    case 'adj_trade':
      return `${adj} ${trade}`
    case 'name_trade':
      return `${npc}'s ${trade}`
    default:
      return `${n1} & ${n2}`
  }
}

export interface Shopkeeper {
  name: string
  race: string
  personality: string
  appearance: string
  quirk: string
}

/** `races` overrides the built-in race list (the app lets DMs supply custom races). */
export function generateShopkeeper(rng: Rng, races: readonly string[] = SHOPKEEPER_POOLS.races): Shopkeeper {
  const first = rng.choice(SHOPKEEPER_FIRST_NAMES)
  const last = rng.choice(SHOPKEEPER_SURNAMES)
  return {
    name: `${first} ${last}`,
    race: rng.choice(races.length ? races : SHOPKEEPER_POOLS.races),
    personality: rng.choice(SHOPKEEPER_POOLS.personalities),
    appearance: rng.choice(SHOPKEEPER_POOLS.appearances),
    quirk: rng.choice(SHOPKEEPER_POOLS.quirks),
  }
}
