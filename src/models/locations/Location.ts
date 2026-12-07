import { IListSchema, numberOf } from '../ListSchema';

/** List: NSPA Locations — web part "NSPA World map". Public locations only. */

/** Size of the map artwork (src/webparts/nspaWorldMap/assets/nato-north-atlantic.svg). */
export const MAP_WIDTH: number = 968;
export const MAP_HEIGHT: number = 320;

export interface ILocation {
  key: string;
  /** Short label in the location list, e.g. "Capellen (HQ)". */
  label: string;
  /** Announced on selection, e.g. "Capellen, Luxembourg · Agency headquarters". */
  description: string;
  /** Marker position in map pixels (0–968 × 0–320). */
  x: number;
  y: number;
}

export const LOCATION_FIELDS: { description: string; mapX: string; mapY: string } = {
  description: 'NspaDescription',
  mapX: 'NspaMapX',
  mapY: 'NspaMapY'
};

const F: typeof LOCATION_FIELDS = LOCATION_FIELDS;

export const LOCATIONS_LIST: IListSchema<ILocation> = {
  key: 'locations',
  title: 'NSPA Locations',
  url: 'Lists/NspaLocations',
  baseTemplate: 100,
  fields: [
    { name: F.description, displayName: 'Description', type: 'Text', required: true,
      description: 'e.g. Capellen, Luxembourg · Agency headquarters' },
    { name: F.mapX, displayName: 'Map X (0–968)', type: 'Number', required: true },
    { name: F.mapY, displayName: 'Map Y (0–320)', type: 'Number', required: true }
  ],
  requiredFields: [F.description, F.mapX, F.mapY],
  select: ['Id', 'Title', F.description, F.mapX, F.mapY],
  orderBy: 'Title asc',
  fromItem: (row: any): ILocation => ({
    key: String(row.Id),
    label: row.Title,
    description: row[F.description] || row.Title,
    x: numberOf(row[F.mapX]),
    y: numberOf(row[F.mapY])
  })
};
