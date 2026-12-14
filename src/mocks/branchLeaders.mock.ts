import { IBranchLeader } from '../webparts/nspaBranchLeadership/components/NspaBranchLeadership';

/** Portrait from the Figma (59:831, "illustrative"), reduced to 240 × 240. */
const portrait: string = require('./assets/branch-leader.jpg');

/** Branch leadership of NSPA / Template · Branch · 1440 (59:828), used in the local workbench. */
export function branchLeadersMock(): IBranchLeader[] {
  return [
    { name: 'Alex Morgan', role: 'Head of Procurement & Operations', photoUrl: portrait }
  ];
}
