/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface Criteria {
  id: string;
  name: string;
  weight: number;
  type: 'benefit' | 'cost';
}

export interface RawCandidate {
  name: string;
  perfScoreID: any; // Can be string or number from upload
  testScore: any;
  specialProjects: any;
  absences: any;
  engagement: any;
  satisfaction: any;
}

export const CRITERIA: Criteria[] = [
  { id: 'C1', name: 'PerfScoreID', weight: 0.25, type: 'benefit' },
  { id: 'C2', name: 'TestScoreID', weight: 0.20, type: 'benefit' },
  { id: 'C3', name: 'SpecialProjectsCount', weight: 0.20, type: 'benefit' },
  { id: 'C4', name: 'Absences', weight: 0.15, type: 'cost' },
  { id: 'C5', name: 'EngagementSurvey', weight: 0.10, type: 'benefit' },
  { id: 'C6', name: 'EmpSatisfaction', weight: 0.10, type: 'benefit' },
];

/**
 * Empty dataset for initial load as per user request.
 */
export const RAW_DATASET: RawCandidate[] = [];
