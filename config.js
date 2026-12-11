window.FRDI_CONFIG = {
  DEFAULT_GL_RULES: { '28305': 'selon le CTRL', '28308': 'Dealer', '28322': 'Dealer', '28327': 'TITLE', '28330': 'Dealer', '28335': '* GROUPE UNIQUE', '28338': 'Dealer', '28342': '-' },

  FIXED_GROUPS: {},

  DEFAULT_308_RATES: [{ j: 'Annexe objectifs annuels', L: -100 }, { j: 'Annexe objectifs annuels - exception client X', L: -50 }],

  LINE_RULES: [
    { acc: '28305', on: 'endc', re: /\bCLIENT EXEMPLE\b/, line: 'GROUPEMENT B', why: 'règle permanente : CLIENT EXEMPLE toujours en GROUPEMENT B' },
    { acc: '28306', on: 'dealer', re: /^(ALPHA|BETA|GAMMA)\b/, line: 'ALPHA', why: 'règle permanente : concessions ALPHA, BETA et GAMMA toujours en ALPHA' }
  ],

  LINE_RENAME: {
    '28306': [{ re: /^GAMMA$/i, to: 'ALPHA', why: 'GAMMA a été rachetée par ALPHA' }],
    '28313': [{ re: /^GAMMA$/i, to: 'ALPHA', why: 'GAMMA a été rachetée par ALPHA' }]
  },

  GROUPEMENTS_RE: /^(GROUPEMENT A|GROUPEMENT B|GROUPEMENT C|GROUPEMENT D)\b/,
  KEEP_ALL_RE: /^(LIGNE DEBITRICE|ELECTRIQUE)\b/,
  LESSOR_EXCEPT_RE: /CLIENT LOUEUR/,

  REF_MAP: {
    '28305': { e: { 'TRANSPORTS EXEMPLE': ['GROUPEMENT A'], 'LOGISTIQUE EXEMPLE': ['GROUPEMENT C'] }, d: {} },
    '28306': { e: { 'LOCATION EXEMPLE': ['CONCESSION NORD'] }, d: {} }
  },

  DEALER_AR: {
    'CONCESSION NORD': ['CONCESSION NORD', 'CONCESSION NORD LILLE'],
    'GAMMA': ['GAMMA', 'ALPHA TRUCKS SUD', 'BETA SUD'],
    'CONCESSION OUEST': ['CONCESSION OUEST', 'GARAGE OUEST']
  },

  LESSORS: ['LOUEUR EXEMPLE', 'CREDIT BAIL EXEMPLE'],

  PDF_MAP: {
    ar: { '28305': { 'CONCESSION NORD': ['GROUPEMENT A', 'GROUPEMENT B'] }, '28306': { 'CONCESSION NORD LILLE': ['CONCESSION NORD'] } },
    sp: { 'CONCESSION NORD': 'CONCESSION NORD', 'CONCESSION NORD LILLE': 'CONCESSION NORD LILLE' },
    type: { 'CONCESSION NORD': 'groupe', 'CONCESSION NORD LILLE': 'groupe' }
  },

  BNS_ALIAS: { 'CONCESSION NORD 59': 'CONCESSION NORD LILLE' },

  CLIENT_ALIASES: { 'GROUPEMENT B': ['GROUPEMENT BETA'] },

  ALIAS_TOKENS: [[/\bGROUPEMENT\s*BETA\b/g, 'GROUPEMENT B'], [/\bELECTRIQUE\b|\bELECTRIC\b/g, 'BEV']]
};
