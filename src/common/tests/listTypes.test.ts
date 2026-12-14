/// <reference types="mocha" />

import { assert } from 'chai';

import { listPickerFilter } from '../listPickerFilter';
import { percentText } from '../format';
import { LIST_ITEMS, LIST_TEMPLATES } from '../../models/listItems/ListItem';

/** NSPA List with custom, contacts and task lists. Run with "gulp test". */
describe('NSPA List: list types', () => {

  describe('listPickerFilter', () => {
    it('returns undefined without templates (the picker uses baseTemplate)', () => {
      assert.isUndefined(listPickerFilter(undefined));
      assert.isUndefined(listPickerFilter([]));
    });

    it('builds an OData filter for one template, visible lists only', () => {
      assert.equal(listPickerFilter([105]), 'Hidden eq false and (BaseTemplate eq 105)');
    });

    it('joins several templates with "or" and ignores duplicates', () => {
      assert.equal(listPickerFilter([100, 105, 100]), 'Hidden eq false and (BaseTemplate eq 100 or BaseTemplate eq 105)');
    });
  });

  describe('LIST_ITEMS', () => {
    it('offers custom, datasheet, contacts and both task list templates', () => {
      assert.deepEqual(LIST_ITEMS.pickerTemplates.slice().sort((a: number, b: number) => a - b), [100, 105, 107, 120, 171]);
    });

    it('still creates a custom list', () => {
      assert.equal(LIST_ITEMS.baseTemplate, LIST_TEMPLATES.customList);
    });
  });

  describe('percentText', () => {
    it('shows task % Complete as a percentage', () => {
      assert.equal(percentText(0.5), '50%');
      assert.equal(percentText(1), '100%');
      assert.equal(percentText('0.25'), '25%');
      assert.equal(percentText(0.333), '33%');
    });

    it('returns an empty text for empty values', () => {
      assert.equal(percentText(null), '');
      assert.equal(percentText(undefined), '');
      assert.equal(percentText(''), '');
    });
  });
});
