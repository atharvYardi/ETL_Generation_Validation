const US_STATES_PROPERTY: Record<string, string> = {
  alabama: 'AL',
  alaska: 'AK',
  arizona: 'AZ',
  arkansas: 'AR',
  california: 'CA',
  colorado: 'CO',
  connecticut: 'CT',
  delaware: 'DE',
  florida: 'FL',
  georgia: 'GA',
  hawaii: 'HI',
  idaho: 'ID',
  illinois: 'IL',
  indiana: 'IN',
  iowa: 'IA',
  kansas: 'KS',
  kentucky: 'KY',
  louisiana: 'LA',
  maine: 'ME',
  maryland: 'MD',
  massachusetts: 'MA',
  michigan: 'MI',
  minnesota: 'MN',
  mississippi: 'MS',
  missouri: 'MO',
  montana: 'MT',
  nebraska: 'NE',
  nevada: 'NV',
  'new hampshire': 'NH',
  'new jersey': 'NJ',
  'new mexico': 'NM',
  'new york': 'NY',
  'north carolina': 'NC',
  'north dakota': 'ND',
  ohio: 'OH',
  oklahoma: 'OK',
  oregon: 'OR',
  pennsylvania: 'PA',
  'rhode island': 'RI',
  'south carolina': 'SC',
  'south dakota': 'SD',
  tennessee: 'TN',
  texas: 'TX',
  utah: 'UT',
  vermont: 'VT',
  virginia: 'VA',
  washington: 'WA',
  'west virginia': 'WV',
  wisconsin: 'WI',
  wyoming: 'WY',
  'district of columbia': 'DC',
};

const US_STATES_BUILDING: Record<string, string> = {
  ...US_STATES_PROPERTY,
  guam: 'GU',
  'marshall islands': 'MH',
  'northern mariana island': 'MP',
  'puerto rico': 'PR',
  'virgin islands': 'VI',
  'armed forces americas': 'AA',
  'armed forces pacific': 'AP',
};

function abbreviate(rawState: string, map: Record<string, string>): string {
  const normalized = rawState.trim().toLowerCase();
  if (normalized.length === 2) {
    return normalized.toUpperCase();
  }
  if (map[normalized]) {
    return map[normalized];
  }
  return rawState;
}

/** VBA GetStateAbbreviationProperty */
export function getStateAbbreviationProperty(rawState: unknown): string {
  return abbreviate(String(rawState ?? ''), US_STATES_PROPERTY);
}

/** VBA GetStateAbbreviation (Building_Filter.bas) */
export function getStateAbbreviationBuilding(rawState: unknown): string {
  return abbreviate(String(rawState ?? ''), US_STATES_BUILDING);
}
