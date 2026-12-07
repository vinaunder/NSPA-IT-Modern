import { IHeroItem } from '../models/hero/HeroItem';

const HERO_MAIN: string = require('./assets/hero-main.jpg');
const HERO_CEPS: string = require('./assets/hero-ceps.jpg');
const HERO_NAMP: string = require('./assets/hero-namp.jpg');

/** Main feature + two tiles from the Figma file (Hero 9:384). */
export function heroMock(): IHeroItem[] {
  return [
    { title: 'Delivering support across the Alliance', eyebrow: 'Featured / Agency overview',
      description: 'Explore our capabilities and how the Agency supports Allies.', linkText: 'Discover our mission',
      url: '#', imageUrl: HERO_MAIN },
    { title: 'Central Europe Pipeline System', eyebrow: 'Programmes', description: '', linkText: '', url: '#', imageUrl: HERO_CEPS },
    { title: 'NATO Airlift Management Programme', eyebrow: 'Partnerships', description: '', linkText: '', url: '#', imageUrl: HERO_NAMP }
  ];
}
