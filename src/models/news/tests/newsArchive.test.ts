/// <reference types="mocha" />

import { assert } from 'chai';

import { INewsItem } from '../NewsItem';
import { filterNews, matchesNews, normalizeText, pageOf, queryWords } from '../newsArchive';

/** Unit tests of the NSPA News archive filter and pages. Run with "gulp test". */

function news(id: number, title: string, summary?: string): INewsItem {
  return { id, title, summary, category: '', audience: '', published: '2026-12-01', source: '' };
}

const ITEMS: INewsItem[] = [
  news(1, 'Supplier Industry Day', 'Registration is open for first-time suppliers.'),
  news(2, 'Portal maintenance on 25 June', 'The intranet will be unavailable from 18:00 to 20:00.'),
  news(3, 'Réunion des opérations', 'Synthèse trimestrielle.'),
  news(4, 'Quarterly operations briefing', undefined)
];

function ids(items: INewsItem[]): number[] { return items.map((n: INewsItem) => n.id); }

function many(count: number): INewsItem[] {
  const items: INewsItem[] = [];
  for (let i: number = 1; i <= count; i++) { items.push(news(i, `News ${i}`)); }
  return items;
}

describe('newsArchive', () => {

  describe('normalizeText / queryWords', () => {
    it('lower-cases, trims and keeps single spaces', () => {
      assert.equal(normalizeText('  Supplier   INDUSTRY\nDay '), 'supplier industry day');
    });

    it('removes accents', () => {
      assert.equal(normalizeText('Réunion Synthèse'), 'reunion synthese');
    });

    it('returns no words for an empty or blank query', () => {
      assert.deepEqual(queryWords(''), []);
      assert.deepEqual(queryWords('   '), []);
      assert.deepEqual(queryWords(undefined), []);
    });

    it('splits the query into words', () => {
      assert.deepEqual(queryWords(' Industry  day '), ['industry', 'day']);
    });
  });

  describe('matchesNews / filterNews', () => {
    it('returns every item (a copy) without a query', () => {
      const result: INewsItem[] = filterNews(ITEMS, '');
      assert.deepEqual(ids(result), [1, 2, 3, 4]);
      assert.notStrictEqual(result, ITEMS);
    });

    it('finds words in the title', () => {
      assert.deepEqual(ids(filterNews(ITEMS, 'maintenance')), [2]);
    });

    it('finds words in the summary', () => {
      assert.deepEqual(ids(filterNews(ITEMS, 'first-time')), [1]);
    });

    it('ignores case and accents', () => {
      assert.deepEqual(ids(filterNews(ITEMS, 'REUNION')), [3]);
      assert.deepEqual(ids(filterNews(ITEMS, 'synthèse')), [3]);
    });

    it('needs every word, in any order, across title and summary', () => {
      assert.deepEqual(ids(filterNews(ITEMS, 'suppliers industry')), [1]);
      assert.deepEqual(ids(filterNews(ITEMS, 'industry maintenance')), []);
    });

    it('matches parts of words', () => {
      assert.deepEqual(ids(filterNews(ITEMS, 'oper')), [3, 4]);
    });

    it('works with items without summary', () => {
      assert.isTrue(matchesNews(ITEMS[3], ['quarterly']));
      assert.isFalse(matchesNews(ITEMS[3], ['registration']));
    });

    it('returns an empty list when nothing matches or there are no items', () => {
      assert.deepEqual(filterNews(ITEMS, 'nothing-like-this'), []);
      assert.deepEqual(filterNews(undefined, 'x'), []);
    });
  });

  describe('pageOf', () => {
    it('returns the first page', () => {
      const p = pageOf(many(25), 0, 12);
      assert.deepEqual([p.page, p.pageCount, p.start, p.end, p.total, p.items.length], [0, 3, 1, 12, 25, 12]);
    });

    it('returns a partial last page', () => {
      const p = pageOf(many(25), 2, 12);
      assert.deepEqual([p.page, p.start, p.end, p.items.length], [2, 25, 25, 1]);
      assert.equal(p.items[0].id, 25);
    });

    it('clamps a page past the end to the last page (shorter result after a new query)', () => {
      const p = pageOf(many(5), 3, 12);
      assert.deepEqual([p.page, p.pageCount, p.start, p.end], [0, 1, 1, 5]);
    });

    it('clamps a negative page to the first page', () => {
      assert.equal(pageOf(many(30), -2, 10).page, 0);
    });

    it('has one empty page without items', () => {
      const p = pageOf([], 0, 12);
      assert.deepEqual([p.page, p.pageCount, p.start, p.end, p.total, p.items.length], [0, 1, 0, 0, 0, 0]);
    });

    it('treats an invalid page size as 1', () => {
      assert.equal(pageOf(many(3), 0, 0).pageCount, 3);
    });
  });
});
