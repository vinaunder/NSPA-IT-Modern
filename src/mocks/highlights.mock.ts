import { IHighlight } from '../models/highlights/Highlight';

const slideCapabilities: string = require('./assets/slide-capabilities.jpg');

/** Slide 1 uses the Figma image; 2–3 show the fallback panel (no imagery in Figma). */
export function highlightsMock(): IHighlight[] {
  return [
    { title: 'Explore NSPA capabilities', imageUrl: slideCapabilities },
    { title: 'Upcoming Industry Days' },
    { title: 'Supplier registration guidance' }
  ];
}
