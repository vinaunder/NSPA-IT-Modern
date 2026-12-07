import { IQuickLink } from '../models/quickLinks/QuickLink';

/** The eight destinations from the Figma file (Quick Links 9:459). URLs are placeholders. */
export function quickLinksMock(): IQuickLink[] {
  return [
    { title: 'ePortal', url: '#', icon: 'world', newTab: false },
    { title: 'Source File', url: '#', icon: 'file', newTab: false },
    { title: 'eBid', url: '#', icon: 'brief', newTab: false },
    { title: 'IT Helpdesk', url: '#', icon: 'headset', newTab: false },
    { title: 'Staff Directory', url: '#', icon: 'people', newTab: false },
    { title: 'Integrity', url: '#', icon: 'shield', newTab: false },
    { title: 'Industry Days', url: '#', icon: 'calendar', newTab: false },
    { title: 'Policies', url: '#', icon: 'file', newTab: false }
  ];
}
