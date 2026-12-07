import { ICelebration } from '../models/celebrations/Celebration';

/** Illustrative entries from the Figma file. */
export function celebrationsMock(): ICelebration[] {
  return [
    { type: 'Birthday', title: 'May birthdays', subtitle: 'Amélie Laurent · 19 May' },
    { type: 'Anniversary', title: '5 years with the Agency', subtitle: 'Daniel Morgan · 20 May' },
    { type: 'Newcomer', title: 'Welcome to Procurement', subtitle: 'Luca Weber · Procurement Office' },
    { type: 'Award', title: 'Peer recognition', subtitle: 'Supplier support team · Service excellence' }
  ];
}
