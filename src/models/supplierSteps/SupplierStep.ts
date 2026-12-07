import { IListSchema } from '../ListSchema';

/** List: Supplier Registration Steps — web part "NSPA Supplier registration progress". */

export type StepState = 'complete' | 'current' | 'upcoming';

export interface ISupplierStep {
  title: string;
  state: StepState;
}

export const SUPPLIER_STEP_FIELDS: { state: string; sortOrder: string } = {
  state: 'NspaStepState',
  sortOrder: 'NspaSortOrder'
};

const F: typeof SUPPLIER_STEP_FIELDS = SUPPLIER_STEP_FIELDS;

/** Choice values in the list → model state. */
const STATE_BY_CHOICE: { [choice: string]: StepState } = { Complete: 'complete', Current: 'current', Upcoming: 'upcoming' };

export const SUPPLIER_STEPS_LIST: IListSchema<ISupplierStep> = {
  key: 'supplierSteps',
  title: 'Supplier Registration Steps',
  url: 'Lists/SupplierRegistrationSteps',
  baseTemplate: 100,
  fields: [
    { name: F.state, displayName: 'State', type: 'Choice', required: true, choices: ['Complete', 'Current', 'Upcoming'] },
    { name: F.sortOrder, displayName: 'Order', type: 'Number', required: true }
  ],
  requiredFields: [F.state, F.sortOrder],
  select: ['Title', F.state],
  orderBy: `${F.sortOrder} asc`,
  fromItem: (row: any): ISupplierStep => ({
    title: row.Title,
    state: STATE_BY_CHOICE[row[F.state]] || 'upcoming'
  })
};
