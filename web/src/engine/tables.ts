// GENERATED once from shop.py (Phase 2 port) — edit freely; shop.py is no longer the source.
// Static tables: shop names, shopkeepers, shop info, source books, tag categories.

/** Source abbreviation → display name. */
export const SOURCE_BOOKS: Record<string, string> = {
  "AAG": "AAG — Astral Adventurer's Guide",
  "AI": "AI — Acquisitions Incorporated",
  "BAM": "BAM — Boo's Astral Menagerie",
  "BGDIA": "BGDIA — Baldur's Gate: Descent into Avernus",
  "BGG": "BGG — Bigby Presents: Glory of the Giants",
  "BMT": "BMT — Book of Many Things",
  "CM": "CM — Candlekeep Mysteries",
  "CRCotN": "CRCotN — Call of the Netherdeep",
  "CoA": "CoA — Chains of Asmodeus",
  "CoS": "CoS — Curse of Strahd",
  "DC": "DC — Divine Contention",
  "DMG'14": "DMG'14 — Dungeon Master's Guide 2014",
  "DMG'24": "DMG'24 — Dungeon Master's Guide 2024",
  "DSotDQ": "DSotDQ — Dragonlance: Shadow of the Dragon Queen",
  "DitLCoT": "DitLCoT — Descent into the Lost Caverns",
  "EET": "EET — Elemental Evil Supplement",
  "EFA": "EFA — Eberron: From Aundair",
  "EGW": "EGW — Explorer's Guide to Wildemount",
  "ERLW": "ERLW — Eberron: Rising from the Last War",
  "FRAiF": "FRAiF — FR: Against the Frostmaiden",
  "FRHoF": "FRHoF — FR: Heroes of the Forgotten Realms",
  "FTD": "FTD — Fizban's Treasury of Dragons",
  "GGR": "GGR — Guildmasters' Guide to Ravnica",
  "GoS": "GoS — Ghosts of Saltmarsh",
  "HftT": "HftT — Hunt for the Thessalhydra",
  "HotB": "HotB — Hoard of the Beast",
  "HotDQ": "HotDQ — Hoard of the Dragon Queen",
  "IDRotF": "IDRotF — Icewind Dale: Rime of the Frostmaiden",
  "JttRC": "JttRC — Journeys through the Radiant Citadel",
  "KftGV": "KftGV — Keys from the Golden Vault",
  "LFL": "LFL — Lightning Fast",
  "LLK": "LLK — Lost Laboratory of Kwalish",
  "LoX": "LoX — Light of Xaryxis",
  "MM'14": "MM'14 — Monster Manual 2014",
  "MOT": "MOT — Mythic Odysseys of Theros",
  "MTF": "MTF — Mordenkainen's Tome of Foes",
  "NF": "NF — Netherdeep",
  "OotA": "OotA — Out of the Abyss",
  "PHB'14": "PHB'14 — Player's Handbook 2014",
  "PHB'24": "PHB'24 — Player's Handbook 2024",
  "PaBTSO": "PaBTSO — Phandelver and Below",
  "PotA": "PotA — Princes of the Apocalypse",
  "QftIS": "QftIS — Quests from the Infinite Staircase",
  "RMBRE": "RMBRE — Rime of the Rimewind",
  "RoT": "RoT — Rise of Tiamat",
  "RoTOS": "RoTOS — Rise of Tiamat Online Supplement",
  "SCAG": "SCAG — Sword Coast Adventurer's Guide",
  "SCC": "SCC — Strixhaven: A Curriculum of Chaos",
  "SDW": "SDW — Sleeping Dragon's Wake",
  "SKT": "SKT — Storm King's Thunder",
  "SatO": "SatO — Spelljammer: Adventures in Space",
  "TCE": "TCE — Tasha's Cauldron of Everything",
  "TGS1": "TGS1 — The Griffon's Saddlebag I",
  "TGS2": "TGS2 — The Griffon's Saddlebag II",
  "TGS3": "TGS3 — The Griffon's Saddlebag III",
  "TGS4": "TGS4 — The Griffon's Saddlebag IV",
  "TGS5": "TGS5 — The Griffon's Saddlebag V",
  "TftYP": "TftYP — Tales from the Yawning Portal",
  "ToA": "ToA — Tomb of Annihilation",
  "VEoR": "VEoR — Vecna: Eve of Ruin",
  "VGM": "VGM — Volo's Guide to Monsters",
  "VRGR": "VRGR — Van Richten's Guide to Ravenloft",
  "WBtW": "WBtW — The Wild Beyond the Witchlight",
  "WDH": "WDH — Waterdeep: Dragon Heist",
  "WDMM": "WDMM — Waterdeep: Dungeon of the Mad Mage",
  "WttHC": "WttHC — Welcome to the Cynosure",
  "XGE": "XGE — Xanathar's Guide to Everything"
}

/** Tag filter categories for the tag picker. */
export const TAG_CATEGORIES: Record<string, string[]> = {
  "Race/Creature": [
    "Drow",
    "Draconic",
    "Dwarven",
    "Elven",
    "Fey",
    "Fiendish",
    "Giant"
  ],
  "Damage/Element": [
    "Acid",
    "Fire",
    "Force",
    "Ice/Cold",
    "Lightning",
    "Necrotic",
    "Poison",
    "Psychic",
    "Radiant",
    "Thunder",
    "Slashing",
    "Piercing",
    "Bludgeoning"
  ],
  "Item Slot/Form": [
    "Adventuring Gear",
    "Ammunition",
    "Artisans",
    "Tools",
    "Amulet/Necklace",
    "Belt",
    "Book/Tome",
    "Boots/Footwear",
    "Card/Deck",
    "Cloak",
    "Dust/Powder",
    "Figurine",
    "Food/Drink",
    "Gloves/Bracers",
    "Headwear",
    "Instrument",
    "Potion",
    "Ring",
    "Rod",
    "Scroll",
    "Staff",
    "Tattoo",
    "Wand",
    "Other",
    "Trade Good",
    "Spellcasting Focus"
  ],
  "Weapon & Armor": [
    "Armor",
    "Finesse",
    "Generic Variant",
    "Heavy Armor",
    "Heavy Weapon",
    "Light Armor",
    "Light Weapon",
    "Medium Armor",
    "Melee",
    "Ranged Weapon",
    "Shield",
    "Thrown",
    "Two-Handed",
    "Versatile",
    "Weapon"
  ],
  "Rarity": [
    "Artifact",
    "Common",
    "Legendary",
    "Mundane",
    "Rare",
    "Uncommon",
    "Very Rare"
  ]
}

/** Word pools for generateShopName, per shop type. */
export const SHOP_NAME_PARTS: Record<string, { adjectives: string[]; nouns: string[]; second_nouns: string[]; trade_words: string[]; npc_names: string[] }> = {
  "Alchemy": {
    "adjectives": [
      "Bubbling",
      "Smoky",
      "Gilded",
      "Cobalt",
      "Silver",
      "Amber",
      "Dripping",
      "Misty",
      "Fizzling",
      "Sputtering",
      "Boiling",
      "Leaking",
      "Crimson",
      "Verdant",
      "Acrid",
      "Fuming"
    ],
    "nouns": [
      "Cauldron",
      "Crucible",
      "Retort",
      "Vial",
      "Flask",
      "Mortar",
      "Phial",
      "Alembic",
      "Tincture",
      "Concoction",
      "Burner",
      "Still"
    ],
    "second_nouns": [
      "Bottle",
      "Smoke",
      "Powder",
      "Fume",
      "Extract",
      "Ember",
      "Flame",
      "Vapour",
      "Ash"
    ],
    "trade_words": [
      "Apothecary",
      "Formulae",
      "Mixtures",
      "Remedies",
      "Concoctions",
      "Philtres",
      "Elixirs",
      "Potions",
      "Distillery"
    ],
    "npc_names": [
      "Mira",
      "Aldric",
      "Yzara",
      "Seraphel",
      "Fizzwick",
      "Madame Voss",
      "Thornwick",
      "Brimstone",
      "Ember",
      "Cobalt",
      "Sable",
      "Orwick",
      "Fenrath"
    ]
  },
  "Blacksmith": {
    "adjectives": [
      "Red",
      "White-Hot",
      "Sooty",
      "Bent",
      "Clanging",
      "Ashen",
      "Deepfire",
      "Glowing",
      "Cracked",
      "Hammered",
      "Scorched"
    ],
    "nouns": [
      "Anvil",
      "Hammer",
      "Forge",
      "Hearth",
      "Trough",
      "Nail",
      "Spark",
      "Slag",
      "Bellows",
      "Tong"
    ],
    "second_nouns": [
      "Flame",
      "Steel",
      "Cinder",
      "Ember",
      "Ash",
      "Coal",
      "Iron",
      "Blade"
    ],
    "trade_words": [
      "Smithy",
      "Forge",
      "Ironworks",
      "Smithworks",
      "Metalworks",
      "Foundry",
      "Works"
    ],
    "npc_names": [
      "Gornak",
      "Halverson",
      "Embric",
      "Bram",
      "Stonemaul",
      "Ironblood",
      "Deepfire",
      "Ashfall",
      "Thunderstrike",
      "Durnok",
      "Heldra",
      "Korrund"
    ]
  },
  "Fletcher": {
    "adjectives": [
      "Singing",
      "Fletched",
      "Taut",
      "Notched",
      "Straight",
      "Loosed",
      "Drawn",
      "Swift",
      "Silent",
      "Keen"
    ],
    "nouns": [
      "Quiver",
      "Arrow",
      "Stave",
      "String",
      "Nock",
      "Bolt",
      "Shaft",
      "Wing",
      "Bow",
      "Fletch"
    ],
    "second_nouns": [
      "Reed",
      "Feather",
      "Yew",
      "Goose-Feather",
      "Birch",
      "Sinew",
      "Ash",
      "Maple"
    ],
    "trade_words": [
      "Archery",
      "Bowyers",
      "Fletchers",
      "Bowworks",
      "Quarrels",
      "Arrowcraft"
    ],
    "npc_names": [
      "Elara",
      "Mirethil",
      "Farryn",
      "Silvan",
      "Windwhisper",
      "Thornfield",
      "Ashwood",
      "Bramblewood",
      "Pinecroft",
      "Sylvara",
      "Hethrin"
    ]
  },
  "General Store": {
    "adjectives": [
      "Dusty",
      "Packed",
      "Cluttered",
      "Overstuffed",
      "Reliable",
      "Common",
      "Wandering",
      "Worn",
      "Trusty",
      "Humble"
    ],
    "nouns": [
      "Counter",
      "Satchel",
      "Shelf",
      "Stall",
      "Purse",
      "Post",
      "Barrel",
      "Crate",
      "Rack"
    ],
    "second_nouns": [
      "Rope",
      "Pack",
      "Goods",
      "Finds",
      "Wares",
      "Odds",
      "Ends"
    ],
    "trade_words": [
      "Mercantile",
      "Provisions",
      "Supplies",
      "Emporium",
      "Wares",
      "Depot",
      "Trading Post",
      "General"
    ],
    "npc_names": [
      "Halvard",
      "Millbrook",
      "Thorngate",
      "Greymarsh",
      "Briarvale",
      "Cobblestone",
      "Dunmore",
      "Aldwick",
      "Ferris",
      "Hadley"
    ]
  },
  "Jeweler & Curiosities": {
    "adjectives": [
      "Gilded",
      "Hidden",
      "Polished",
      "Glinting",
      "Shining",
      "Whispering",
      "Lustrous",
      "Peculiar",
      "Gleaming",
      "Veiled"
    ],
    "nouns": [
      "Gem",
      "Jewel",
      "Stone",
      "Cabinet",
      "Hoard",
      "Cache",
      "Trinket",
      "Find",
      "Vault",
      "Eye"
    ],
    "second_nouns": [
      "Onyx",
      "Opal",
      "Varnish",
      "Luster",
      "Pearl",
      "Sapphire",
      "Garnet",
      "Crystal",
      "Amber"
    ],
    "trade_words": [
      "Jewellers",
      "Gems",
      "Treasures",
      "Curios",
      "Oddments",
      "Ornaments",
      "Antiquities"
    ],
    "npc_names": [
      "Tindra",
      "Aurelius",
      "Crystalveil",
      "Silverthread",
      "Velvet",
      "Opalvane",
      "Lumen",
      "Gemwright",
      "Sorra",
      "Nilvaris"
    ]
  },
  "Magic": {
    "adjectives": [
      "Arcane",
      "Enchanted",
      "Glowing",
      "Runic",
      "Umbral",
      "Veilborn",
      "Starlit",
      "Bound",
      "Drifting",
      "Mystic",
      "Wandering",
      "Whispering",
      "Sigil-Touched"
    ],
    "nouns": [
      "Attic",
      "Cache",
      "Shelf",
      "Grimoire",
      "Tome",
      "Pocket",
      "Circle",
      "Vestibule",
      "Nook",
      "Alcove"
    ],
    "second_nouns": [
      "Seal",
      "Sorcery",
      "Mist",
      "Veil",
      "Rune",
      "Sigil",
      "Cantrip",
      "Aether",
      "Void"
    ],
    "trade_words": [
      "Magicka",
      "Arcana",
      "Enchantments",
      "Wares",
      "Curios",
      "Magics",
      "Emporium",
      "Curiosities"
    ],
    "npc_names": [
      "Mystara",
      "Vexor",
      "Elara",
      "Mirrorgate",
      "Aethermist",
      "Umbral",
      "Stardust",
      "Veilborn",
      "Zephyra",
      "Mordecai",
      "Thessaly",
      "Ilvar"
    ]
  },
  "Scribe & Scroll": {
    "adjectives": [
      "Blotted",
      "Dusty",
      "Sealed",
      "Pressed",
      "Open",
      "Careful",
      "Illumined",
      "Faded",
      "Inked",
      "Worn"
    ],
    "nouns": [
      "Quill",
      "Feather",
      "Folio",
      "Seal",
      "Hand",
      "Letter",
      "Page",
      "Tome",
      "Scroll",
      "Script"
    ],
    "second_nouns": [
      "Parchment",
      "Candle",
      "Vellum",
      "Ink",
      "Sigil",
      "Wax",
      "Reed",
      "Ribbon",
      "Clasp"
    ],
    "trade_words": [
      "Scrivenery",
      "Transcripts",
      "Scrollworks",
      "Scripts",
      "Manuscripts",
      "Calligraphy",
      "Bindery"
    ],
    "npc_names": [
      "Aldenmoor",
      "Thornwick",
      "Pencraft",
      "Reedham",
      "Memoranda",
      "Vellum",
      "Inksworth",
      "Quillsby",
      "Harrold",
      "Cressida"
    ]
  },
  "Stables & Outfitter": {
    "adjectives": [
      "Dusty",
      "Muddy",
      "Padded",
      "Tired",
      "Open",
      "Stamping",
      "Cobbled",
      "Worn",
      "Weathered"
    ],
    "nouns": [
      "Hoof",
      "Saddle",
      "Shoe",
      "Paddock",
      "Yard",
      "Spur",
      "Gate",
      "Stable",
      "Post"
    ],
    "second_nouns": [
      "Tack",
      "Trail",
      "Feed",
      "Bridle",
      "Stirrup",
      "Harness",
      "Rein",
      "Mane"
    ],
    "trade_words": [
      "Stables",
      "Livery",
      "Outfitters",
      "Equestrian",
      "Mounts",
      "Feed & Tack"
    ],
    "npc_names": [
      "Ironmane",
      "Farrow",
      "Thunderhoof",
      "Crossroads",
      "Briarvale",
      "Greystream",
      "Cloverfield",
      "Stonepath",
      "Willowmere",
      "Crestfall",
      "Dusthoof",
      "Mirren"
    ]
  }
}

/** Name patterns, picked uniformly. */
export const NAME_PATTERNS = [
  "the_adj_noun",
  "name_noun",
  "the_noun_and_noun",
  "adj_trade",
  "name_trade",
  "noun_and_noun"
] as const

export const SHOPKEEPER_POOLS: Record<'races' | 'personalities' | 'appearances' | 'quirks', string[]> = {
  "races": [
    "Human",
    "Dwarf",
    "Elf",
    "Half-Elf",
    "Half-Orc",
    "Gnome",
    "Halfling",
    "Tiefling",
    "Dragonborn",
    "Goliath",
    "Aasimar",
    "Tabaxi",
    "Kenku",
    "Lizardfolk",
    "Tortle",
    "Firbolg",
    "Shadar-kai",
    "Sea Elf",
    "Wood Elf",
    "Deep Gnome"
  ],
  "personalities": [
    "Gruff but fair — few words, honest prices",
    "Overly cheerful — smiles through every haggle",
    "Paranoid and suspicious — eyes the door constantly",
    "Warm and motherly — treats every customer like kin",
    "Sarcastic and witty — a quip for every question",
    "Absent-minded — frequently loses track of their own sentences",
    "Deeply proud of their craft — lectures if given the chance",
    "Hates small talk — get to the point or get out",
    "Gossipy — knows every rumour in town",
    "Mournful — carries some old grief they won't explain",
    "Boastful — exaggerates every story dramatically",
    "Nervous — startles easily and speaks too fast",
    "Philosophical — turns any transaction into a meditation",
    "Blunt to the point of rudeness — but means well",
    "Theatrical — describes every item like a market-day barker",
    "Exhausted — running this shop alone and showing it",
    "Calculating — mentally tallying the profit of every word",
    "Curious — peppers customers with questions about their travels",
    "Devout — quietly prays before each transaction",
    "Former adventurer — has strong opinions on everything you pick up"
  ],
  "appearances": [
    "Broad-shouldered with calloused, ink-stained hands",
    "Slight and quick-moving, always straightening something",
    "Tall with sharp eyes that miss nothing",
    "Short and round, perpetually dusted with their trade",
    "Weathered face, grey-streaked hair pulled back tightly",
    "Impeccably dressed despite the grimy surroundings",
    "Covered in old burn scars they never mention",
    "Missing two fingers on the left hand",
    "Wears an excessive number of rings",
    "Smells strongly of their trade's particular materials",
    "Has a prominent scar across the bridge of the nose",
    "Remarkably young-looking for someone who's 'been here forty years'",
    "Squinting — needs spectacles but refuses to admit it",
    "Hair stands up in wild directions no matter what they do",
    "Immaculately groomed, not a hair out of place",
    "Tattooed arms visible beneath rolled-up sleeves",
    "Wears a coin on a cord around the neck — never explains it",
    "One eye is glass, the other studies you very carefully",
    "Moves with an old injury — favours the left leg",
    "Always has a mug of something nearby, perpetually half-drunk"
  ],
  "quirks": [
    "Hums tunelessly while they work",
    "Refuses to sell anything on a Tuesday",
    "Keeps a small shrine to a forgotten deity behind the counter",
    "Writes everything down in a tiny leather journal",
    "Absolutely hates rats — will stop mid-sentence if one appears",
    "Insists on sealing every deal with a handshake",
    "Calls every customer 'friend' regardless of history",
    "Never gives change — rounds prices in their favour, always",
    "Has a cat that sits on the counter and judges everyone",
    "Speaks in a heavy regional accent they've never lost",
    "Recites prices in rhyming couplets when in a good mood",
    "Refuses to discuss where certain items came from"
  ]
}

export const SHOPKEEPER_FIRST_NAMES: string[] = [
  "Aldric",
  "Mira",
  "Gornak",
  "Elara",
  "Thornwick",
  "Sable",
  "Fenrath",
  "Cressida",
  "Velthurin",
  "Halvard",
  "Tindra",
  "Aurelius",
  "Mystara",
  "Vexor",
  "Gretta",
  "Tobbin",
  "Mirla",
  "Aldous",
  "Bram",
  "Heldra",
  "Durnok",
  "Sylvara",
  "Farryn",
  "Odalys",
  "Rennick",
  "Isolde",
  "Cassian",
  "Velka",
  "Storn",
  "Wren",
  "Lukas",
  "Petra",
  "Aldwyn",
  "Serith",
  "Naeris"
]

export const SHOPKEEPER_SURNAMES: string[] = [
  "Ironforge",
  "Ashfall",
  "Briarvale",
  "Gemwright",
  "Coldmere",
  "Quillsby",
  "Copperkettle",
  "Dusthoof",
  "Hearthstone",
  "Varnish",
  "Dunwall",
  "Opalvane",
  "Thorngate",
  "Millbrook",
  "Stonemaul",
  "Inksworth",
  "Greymarsh",
  "Windwhisper",
  "Bramblewood",
  "Crestfall"
]

/** Shop Info tab: description + services per shop type. */
export const SHOP_INFO: Record<string, { description: string; services: { name: string; description: string; cost: string }[] }> = {
  "Alchemy": {
    "description": "A shop steeped in the smell of reagents and smoke. Alchemists stock potions, tinctures, and curative compounds for travellers and locals alike.",
    "services": [
      {
        "name": "Potion Identification",
        "description": "Identify unknown liquids; fee varies by complexity.",
        "cost": "5gp – 25gp"
      },
      {
        "name": "Custom Potions",
        "description": "Bespoke compounds brewed to specification.",
        "cost": "50gp – 300gp  |  1d4+1 days lead time"
      },
      {
        "name": "Ingredient Appraisal",
        "description": "Assess the value and potency of raw alchemical materials.",
        "cost": "5gp – 10gp per sample"
      },
      {
        "name": "Poison Testing",
        "description": "Discreet testing of substances for toxins or adulterants.",
        "cost": "10gp – 25gp"
      }
    ]
  },
  "Blacksmith": {
    "description": "A forge that works iron and steel into tools, weapons, and hardware. The smell of hot metal and coal smoke hangs over everything.",
    "services": [
      {
        "name": "Weapon & Armour Repair",
        "description": "Restore damaged gear to serviceable condition.",
        "cost": "10%–20% of item value  (min. 10gp)"
      },
      {
        "name": "Custom Forging",
        "description": "Commission bespoke blades, armour pieces, or fittings.",
        "cost": "Negotiated"
      },
      {
        "name": "Material Appraisal",
        "description": "Assess the quality and value of raw metal stock.",
        "cost": "5gp – 10gp"
      },
      {
        "name": "Hardening & Tempering",
        "description": "Improve edge retention and durability of existing blades.",
        "cost": "25gp – 50gp"
      },
      {
        "name": "Tool Fabrication",
        "description": "Craft specialist tools and hardware to order.",
        "cost": "10gp – 25gp"
      }
    ]
  },
  "Fletcher": {
    "description": "A specialist in ranged arms — bows, crossbows, bolts, and arrows. Good fletchers are valued by hunters, militia, and adventurers alike.",
    "services": [
      {
        "name": "Arrow & Bolt Crafting",
        "description": "Custom ammunition fletched to specification.",
        "cost": "Negotiated"
      },
      {
        "name": "Bow Stringing",
        "description": "Restring and re-wax bowstrings for optimal performance.",
        "cost": "1gp – 5gp"
      },
      {
        "name": "Weapon Tuning",
        "description": "Adjust draw weight, balance, and sighting on existing bows.",
        "cost": "Negotiated"
      },
      {
        "name": "Custom Orders",
        "description": "Commission specialty bows or crossbows with lead time.",
        "cost": "50gp – 300gp + item value  |  1d4+1 days lead time"
      }
    ]
  },
  "General Store": {
    "description": "A catch-all trading post stocking the everyday needs of travellers and townsfolk — rope, rations, tools, and a little bit of everything.",
    "services": []
  },
  "Jeweler & Curiosities": {
    "description": "A cabinet of glittering things — gems, fine jewellery, and oddities of uncertain provenance. The proprietor has an eye for the unusual.",
    "services": [
      {
        "name": "Gem Appraisal",
        "description": "Professional valuation of stones and jewellery.",
        "cost": "5gp – 50gp"
      },
      {
        "name": "Jewellery Repair",
        "description": "Restore clasps, reset stones, and clean tarnished pieces.",
        "cost": "10gp – 50gp depending on damage"
      },
      {
        "name": "Pawn",
        "description": "Loans in exchange for items of value; see Sell Item tab.",
        "cost": "~80% of item's value"
      },
      {
        "name": "Consignment",
        "description": "Sell items through the shop for a cut of the final price.",
        "cost": "Payment on sale"
      }
    ]
  },
  "Magic": {
    "description": "A repository of enchanted items, arcane supplies, and magical oddities. The shelves hold more than they appear to.",
    "services": [
      {
        "name": "Item Identification",
        "description": "Identify magic items; appointment preferred.",
        "cost": "10gp – 100gp"
      },
      {
        "name": "Attunement Consultation",
        "description": "Guidance on safely attuning to new magic items.",
        "cost": "15gp – 30gp"
      },
      {
        "name": "Reagent & Supply Sales",
        "description": "Spell components, inks, crystals, and ritual materials.",
        "cost": "5gp – 25gp"
      },
      {
        "name": "Custom Enchantment",
        "description": "Commission enchantments on items you supply; long lead times.",
        "cost": "500+gp + material components  |  d12+7 days lead time"
      }
    ]
  },
  "Scribe & Scroll": {
    "description": "A quiet shop of ink, parchment, and careful hands. Scribes produce documents, copy texts, and transcribe spells with meticulous precision.",
    "services": [
      {
        "name": "Scroll Transcription",
        "description": "Copy spells onto scroll for later casting.",
        "cost": "25gp per spell level"
      },
      {
        "name": "Copying & Illumination",
        "description": "Duplicate books, maps, and manuscripts to order.",
        "cost": "5gp – 25gp per page"
      },
      {
        "name": "Spell Research",
        "description": "Reference library available to scholars for a daily fee.",
        "cost": "15gp per day"
      },
      {
        "name": "Translation",
        "description": "Translate texts from obscure languages given sufficient time.",
        "cost": "10gp – 50gp depending on language obscurity"
      }
    ]
  },
  "Stables & Outfitter": {
    "description": "A livery stable and outfitter supplying mounts, tack, and travel gear for those heading out on the road.",
    "services": [
      {
        "name": "Mount Boarding",
        "description": "Safe stabling, feed, and grooming by the night or week.",
        "cost": "1gp/day"
      },
      {
        "name": "Mount Hire",
        "description": "Rent a mount for local travel; deposit required.",
        "cost": "1gp – 5gp/day  +  30gp returnable deposit"
      },
      {
        "name": "Farrier Services",
        "description": "Shoeing, hoof care, and basic veterinary assessment.",
        "cost": "5sp – 2gp"
      }
    ]
  }
}

/** General world cost tables (inn, meals, travel, labour). */
export const GENERAL_INFO: { name: string; description: string; rows: { tier: string; description: string; cost: string }[] }[] = [
  {
    "name": "Inn & Lodging",
    "description": "Nightly room rate, including a bed and basic security for belongings.",
    "rows": [
      {
        "tier": "Squalid",
        "description": "Cot in a common room; vermin likely.",
        "cost": "7 cp / night"
      },
      {
        "tier": "Poor",
        "description": "Small private room, thin walls.",
        "cost": "1 sp / night"
      },
      {
        "tier": "Modest",
        "description": "Clean room, basic amenities.",
        "cost": "5 sp / night"
      },
      {
        "tier": "Comfortable",
        "description": "Furnished room, locking door.",
        "cost": "8 sp / night"
      },
      {
        "tier": "Wealthy",
        "description": "Well-appointed room, attentive staff.",
        "cost": "2 gp / night"
      },
      {
        "tier": "Aristocratic",
        "description": "Suite with fine furnishings, full service.",
        "cost": "4 gp / night"
      }
    ]
  },
  {
    "name": "Meals",
    "description": "Cost of a single meal from a tavern or inn kitchen, by quality.",
    "rows": [
      {
        "tier": "Squalid",
        "description": "Stale bread, watered gruel.",
        "cost": "3 cp"
      },
      {
        "tier": "Poor",
        "description": "Cold meat, bread, and thin ale.",
        "cost": "6 cp"
      },
      {
        "tier": "Modest",
        "description": "Hot stew, fresh bread, house ale.",
        "cost": "3 sp"
      },
      {
        "tier": "Comfortable",
        "description": "Roasted meat, vegetables, decent wine.",
        "cost": "5 sp"
      },
      {
        "tier": "Wealthy",
        "description": "Multiple courses, quality wine.",
        "cost": "8 sp"
      },
      {
        "tier": "Aristocratic",
        "description": "Fine cuisine, rare vintages.",
        "cost": "2 gp"
      }
    ]
  },
  {
    "name": "Travel & Transport",
    "description": "Common costs for overland and sea travel.",
    "rows": [
      {
        "tier": "Horse (hire)",
        "description": "Riding horse, short or local travel.",
        "cost": "2 gp / day  +  deposit"
      },
      {
        "tier": "Carriage (coach)",
        "description": "Passenger coach between settlements.",
        "cost": "3 cp / mile"
      },
      {
        "tier": "Ship Passage",
        "description": "Berth aboard a merchant vessel.",
        "cost": "1 sp / mile"
      },
      {
        "tier": "Messenger",
        "description": "Letter delivery within a city.",
        "cost": "2 cp"
      },
      {
        "tier": "Messenger (long)",
        "description": "Cross-district or inter-city delivery.",
        "cost": "1 – 2 sp"
      }
    ]
  },
  {
    "name": "Hired Labour",
    "description": "Daily wages for hired help, per person.",
    "rows": [
      {
        "tier": "Unskilled",
        "description": "Labourer, porter, or general hand.",
        "cost": "2 sp / day"
      },
      {
        "tier": "Skilled",
        "description": "Artisan, guide, or trained specialist.",
        "cost": "2 gp / day"
      },
      {
        "tier": "Mercenary",
        "description": "Armed escort.",
        "cost": "2 gp / day"
      },
      {
        "tier": "Spellcaster",
        "description": "Minor magical assistance.",
        "cost": "Negotiated"
      }
    ]
  }
]
