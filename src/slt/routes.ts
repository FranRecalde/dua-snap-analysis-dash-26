/**
 * Role-ready routing structure for Class Snapshot Dashboard.
 * Supports Hub, SLT (Senior Leadership Team), and HoD (Head of Department) sections.
 * Roles are structurally wired so SLT-only / HoD-only access control can be enabled later
 * without changing components or navigation plumbing.
 */

export type AppSection = 'hub' | 'slt' | 'hod';

export type UserRole = 'ALL' | 'SLT' | 'HOD';

export interface SectionDefinition {
  id: AppSection;
  label: string;
  shortLabel: string;
  description: string;
  allowedRoles: UserRole[];
}

export const SECTION_DEFINITIONS: Record<AppSection, SectionDefinition> = {
  hub: {
    id: 'hub',
    label: 'Landing Hub',
    shortLabel: 'Hub',
    description: 'Choose between whole-school SLT analysis and department HoD analysis.',
    allowedRoles: ['ALL', 'SLT', 'HOD']
  },
  slt: {
    id: 'slt',
    label: 'Senior Leadership Team (SLT)',
    shortLabel: 'SLT',
    description: 'Whole-school Bromcom Result Broadsheet comparison, subject residuals, group gaps, and executive exports.',
    allowedRoles: ['ALL', 'SLT']
  },
  hod: {
    id: 'hod',
    label: 'Head of Department (HoD)',
    shortLabel: 'HoD',
    description: 'Class and subject mock analysis, QLA diagnostics, RAP Word plans, and individual student progress.',
    allowedRoles: ['ALL', 'HOD', 'SLT']
  }
};

/**
 * Currently returns true for all authenticated staff (role enforcement not yet turned on).
 * When RBAC is enabled later, pass the authenticated user's role ('SLT' | 'HOD') here.
 */
export function canAccessSection(role: UserRole = 'ALL', section: AppSection = 'hub'): boolean {
  if (role === 'ALL') return true;
  const def = SECTION_DEFINITIONS[section];
  if (!def) return false;
  return def.allowedRoles.includes(role);
}

export function getAccessibleSections(role: UserRole = 'ALL'): SectionDefinition[] {
  return (['hub', 'slt', 'hod'] as AppSection[])
    .filter(id => canAccessSection(role, id))
    .map(id => SECTION_DEFINITIONS[id]);
}

export function parseSectionFromHash(hash: string): AppSection {
  const cleaned = String(hash || '').replace(/^#\/?/, '').trim().toLowerCase();
  if (cleaned === 'slt' || cleaned.startsWith('slt/')) return 'slt';
  if (cleaned === 'hod' || cleaned.startsWith('hod/')) return 'hod';
  return 'hub';
}
