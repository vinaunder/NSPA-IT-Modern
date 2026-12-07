import { ISupplierStep } from '../models/supplierSteps/SupplierStep';

/** Registration phases from the Figma file. */
export function supplierStepsMock(): ISupplierStep[] {
  return [
    { title: 'NCAGE', state: 'complete' },
    { title: 'Source File', state: 'current' },
    { title: 'Declaration of Eligibility', state: 'upcoming' },
    { title: 'RFP / eBid', state: 'upcoming' }
  ];
}
