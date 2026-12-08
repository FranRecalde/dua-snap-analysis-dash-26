import React from 'react';
import { ArrowRight, BarChart3, Building2, Home, LogOut } from 'lucide-react';
import { AppSection, canAccessSection, UserRole } from './routes';

export const TopSectionSwitcher: React.FC<{
  activeSection: AppSection;
  role: UserRole;
  onNavigate: (section: AppSection) => void;
  onLogout: () => void;
}> = ({ activeSection, role, onNavigate, onLogout }) => {
  return (
    <header className="sticky top-0 z-40 bg-[#1c2421] text-[#eaf3eb] border-b-2 border-[#2e6930] no-print shadow-md">
      <div className="max-w-[1280px] mx-auto px-5 h-13 flex items-center justify-between gap-6">
        <button
          type="button"
          onClick={() => onNavigate('hub')}
          className="flex items-center gap-2.5 text-xs font-bold tracking-wider uppercase text-white hover:text-[#a8d5ad] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <span className="inline-flex items-center justify-center w-6 h-6 rounded bg-[#2e6930] text-white text-xs font-extrabold">
            D
          </span>
          <span>Dixons Unity Academy</span>
          <span className="hidden md:inline text-[#2e6930]">·</span>
          <span className="hidden md:inline text-[#a8d5ad] font-semibold">Leeds</span>
        </button>

        <nav className="flex items-center gap-2 text-xs font-semibold" aria-label="Workspace Switcher">
          <button
            type="button"
            onClick={() => onNavigate('hub')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              activeSection === 'hub'
                ? 'bg-[#2e6930] border-[#4ade80]/40 text-white shadow-sm'
                : 'border-transparent text-[#cbd5e1] hover:bg-[#1f2a26] hover:text-white'
            }`}
          >
            <Home className="w-3.5 h-3.5" />
            Hub
          </button>

          {canAccessSection(role, 'slt') && (
            <button
              type="button"
              onClick={() => onNavigate('slt')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeSection === 'slt'
                  ? 'bg-[#2e6930] border-[#4ade80]/40 text-white shadow-sm'
                  : 'border-transparent text-[#cbd5e1] hover:bg-[#1f2a26] hover:text-white'
              }`}
            >
              <Building2 className="w-3.5 h-3.5" />
              SLT Whole-School
            </button>
          )}

          {canAccessSection(role, 'hod') && (
            <button
              type="button"
              onClick={() => onNavigate('hod')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                activeSection === 'hod'
                  ? 'bg-[#2e6930] border-[#4ade80]/40 text-white shadow-sm'
                  : 'border-transparent text-[#cbd5e1] hover:bg-[#1f2a26] hover:text-white'
              }`}
            >
              <BarChart3 className="w-3.5 h-3.5" />
              HoD Department
            </button>
          )}
        </nav>

        <div className="flex items-center gap-2.5 shrink-0">
          <span className="hidden lg:inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-[#2e6930]/25 border border-[#a8d5ad]/35 text-[#a8d5ad] text-[11px] font-semibold whitespace-nowrap">
            <span className="w-1.5 h-1.5 rounded-full bg-[#4ade80] shadow-[0_0_6px_#4ade80]" />
            Browser-Only &amp; Private
          </span>
          <button
            type="button"
            onClick={onLogout}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-[#f8fafc] bg-[#1f2a26] hover:bg-[#2d3c36] border border-[#2d3c36] rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <LogOut className="w-3.5 h-3.5" />
            Sign out
          </button>
        </div>
      </div>
    </header>
  );
};

export const LandingHub: React.FC<{
  role: UserRole;
  onSelectSection: (section: 'slt' | 'hod') => void;
}> = ({ role, onSelectSection }) => {
  const canSlt = canAccessSection(role, 'slt');
  const canHod = canAccessSection(role, 'hod');

  return (
    <main className="min-h-[calc(100vh-52px)] bg-[#0e1412] text-[#f8fafc] flex items-center justify-center px-5 py-12">
      <div className="w-full max-w-[1040px] space-y-8">
        {/* Masthead mirroring HoD .app-header */}
        <div className="bg-[#161e1b] border border-[#2d3c36] border-l-[5px] border-l-[#2e6930] rounded-lg px-6 py-5 shadow-md flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-4">
            <div className="w-13 h-13 rounded-md bg-[#2e6930] text-white flex items-center justify-center shrink-0 shadow-md">
              <Building2 className="w-7 h-7" />
            </div>
            <div>
              <div className="text-xs font-extrabold tracking-widest uppercase text-[#4ade80]">
                DIXONS UNITY ACADEMY
              </div>
              <h1 className="text-2xl font-bold text-[#f8fafc] tracking-tight mt-0.5">
                Assessment Analytics Hub
              </h1>
              <p className="text-sm text-[#94a3b8] mt-0.5">
                Choose your workspace — whole-school SLT broadsheet comparisons or Head of Department class analysis.
              </p>
            </div>
          </div>
          <span className="inline-flex items-center px-3.5 py-1.5 rounded-full bg-[#16291b] border border-[#235025] text-[#4ade80] text-xs font-bold tracking-wide">
            Integrity · Resilience · Respect
          </span>
        </div>

        {/* Two Large Workspace Cards */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6 items-stretch">
          {canSlt && (
            <button
              type="button"
              onClick={() => onSelectSection('slt')}
              className="group text-left bg-[#161e1b] border border-[#2d3c36] hover:border-[#2e6930] hover:bg-[#1a2520] rounded-lg p-7 transition-all shadow-md hover:shadow-lg flex flex-col justify-between cursor-pointer focus:outline-none focus-visible:ring-2 focus-visible:ring-[#4ade80]"
            >
              <div>
                <div className="flex items-center justify-between gap-3 mb-5">
                  <div className="w-12 h-12 rounded-md bg-[#16291b] border border-[#235025] text-[#4ade80] flex items-center justify-center">
                    <Building2 className="w-6 h-6" />
                  </div>
                  <span className="px-2.5 py-1 rounded-full bg-[#052e16] border border-[#166534] text-[#4ade80] text-[11px] font-bold tracking-wide uppercase">
                    Whole-School
                  </span>
                </div>
                <h2 className="text-2xl font-bold text-[#f8fafc]">SLT</h2>
                <p className="text-xs font-bold uppercase tracking-wider text-[#4ade80] mt-1">
                  Senior Leadership Team · Bromcom Result Broadsheet
                </p>
                <p className="text-sm text-[#cbd5e1] mt-3 leading-relaxed">
                  Compare June and November cohort broadsheets with Attainment 8, estimated Progress 8, subject residuals, equity group gaps, attendance overlap, borderline lists, and executive PowerPoint &amp; PDF packs.
                </p>
              </div>
              <div className="mt-7 pt-4 border-t border-[#2d3c36] flex items-center justify-between text-xs font-bold text-[#4ade80]">
                <span>Open SLT Workspace</span>
                <ArrowRight className="w-4 h-4 transition-transform group-hover:translate-x-1" />
              </div>
            </button>
          )}

          {canHod && (
            <button
              type="button"
              onClick={() => onSelectSection('hod')}
              className="group text-left bg-[#161e1b] border border-[#2d3c36] hover:border-[#2e6930] hover:bg-[#1a2520] rounded-lg p-7 transition-all shadow-md hover:shadow-lg flex flex-col justify-between cursor-pointer focus:outline-none focus-visible:ring-2 focus-visible:ring-[#4ade80]"
            >
              <div>
                <div className="flex items-center justify-between gap-3 mb-5">
                  <div className="w-12 h-12 rounded-md bg-[#16291b] border border-[#235025] text-[#4ade80] flex items-center justify-center">
                    <BarChart3 className="w-6 h-6" />
                  </div>
                  <span className="px-2.5 py-1 rounded-full bg-[#1f2a26] border border-[#2d3c36] text-[#cbd5e1] text-[11px] font-bold tracking-wide uppercase">
                    Department
                  </span>
                </div>
                <h2 className="text-2xl font-bold text-[#f8fafc]">HoD</h2>
                <p className="text-xs font-bold uppercase tracking-wider text-[#4ade80] mt-1">
                  Head of Department · Subject &amp; Class Dashboard
                </p>
                <p className="text-sm text-[#cbd5e1] mt-3 leading-relaxed">
                  Analyse class mock attainment, distance from grade 5, Question Level Analysis (QLA), class movement, Raising Attainment Plans (Word), and individual student progress exports.
                </p>
              </div>
              <div className="mt-7 pt-4 border-t border-[#2d3c36] flex items-center justify-between text-xs font-bold text-[#4ade80]">
                <span>Open HoD Workspace</span>
                <ArrowRight className="w-4 h-4 transition-transform group-hover:translate-x-1" />
              </div>
            </button>
          )}
        </div>

        <p className="text-center text-xs text-[#94a3b8]">
          All pupil files are processed locally in this browser and held in memory only — never written to local storage.
        </p>
      </div>
    </main>
  );
};
