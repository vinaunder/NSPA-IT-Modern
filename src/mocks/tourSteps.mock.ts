import { ITourStep } from '../models/tour/TourStep';

/** Sample steps of the NSPA Welcome tour (web part without a steps list). */
export function tourStepsMock(): ITourStep[] {
  return [
    { id: 1, title: 'Welcome to the NSPA intranet',
      body: 'This short tour shows where to find news, documents and the tools you use every day.\nIt takes about a minute.' },
    { id: 2, title: 'Find your way with the NSPA Network bar',
      body: 'The bar at the top of every page links to the main areas of the intranet. Point at a menu to see its pages.' },
    { id: 3, title: 'Stay informed',
      body: 'News and announcements on the home page are updated every day. Open "All news" to search older posts.' },
    { id: 4, title: 'Search everything',
      body: 'Use the search box in the header to find pages, documents and people across the intranet.' },
    { id: 5, title: 'Need help?',
      body: 'The links in the footer lead to IT support, the FAQ and useful contacts. You can take this tour again from the home page.' }
  ];
}
