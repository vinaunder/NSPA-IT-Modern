import { ILocation } from '../models/locations/Location';

/** Public NSPA locations; positions match the dots drawn in the Figma map artwork. */
export function locationsMock(): ILocation[] {
  return [
    { key: 'capellen', label: 'Capellen (HQ)', description: 'Capellen, Luxembourg · Agency headquarters', x: 733, y: 171.3 },
    { key: 'versailles', label: 'Versailles (CEPS)', description: 'Versailles, France · CEPS', x: 714.6, y: 176.8 },
    { key: 'papa', label: 'Pápa (Airlift)', description: 'Pápa, Hungary · Airlift', x: 787.6, y: 186.4 },
    { key: 'taranto', label: 'Taranto (SOC)', description: 'Taranto, Italy · SOC', x: 786.5, y: 231 }
  ];
}
