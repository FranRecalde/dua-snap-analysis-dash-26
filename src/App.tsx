import { useCallback, useEffect, useRef, useState } from 'react';
import templateHtml from './template.html?raw';
import { initApp } from './app.js';
import './styles.css';
import { AppSection, canAccessSection, parseSectionFromHash, UserRole } from './slt/routes';
import { LandingHub, TopSectionSwitcher } from './slt/LandingHub';
import { SltDashboard } from './slt/SltDashboard';

const SESSION_AUTH_KEY = 'class_snapshot_auth_session';

// Extract the dashboard markup from template.html (everything inside <body>...</body> minus script tags)
const dashboardMarkup = templateHtml
  .replace(/^[\s\S]*?<body[^>]*>/i, '')
  .replace(/<\/body>[\s\S]*$/i, '')
  .replace(/<script[\s\S]*?<\/script>/gi, '')
  .trim();

function readInitialAuth(): boolean {
  try {
    return typeof sessionStorage !== 'undefined' && sessionStorage.getItem(SESSION_AUTH_KEY) === 'authenticated';
  } catch {
    return false;
  }
}

export default function App() {
  const [isAuthenticated, setIsAuthenticated] = useState<boolean>(readInitialAuth);
  const [section, setSection] = useState<AppSection>(() => {
    if (typeof window === 'undefined') return 'hub';
    const hashSection = parseSectionFromHash(window.location.hash);
    return hashSection;
  });
  const [sessionEpoch, setSessionEpoch] = useState(0);
  // Role-ready: currently 'ALL' (no role enforcement enabled yet); wire to user role when RBAC is activated.
  const userRole: UserRole = 'ALL';
  const prevAuthRef = useRef<boolean>(isAuthenticated);

  useEffect(() => {
    initApp();
  }, []);

  useEffect(() => {
    const onAuthChange = (event: Event) => {
      const custom = event as CustomEvent<{ authenticated?: boolean }>;
      const nextAuth =
        typeof custom.detail?.authenticated === 'boolean'
          ? custom.detail.authenticated
          : readInitialAuth();

      const wasAuth = prevAuthRef.current;
      prevAuthRef.current = nextAuth;
      setIsAuthenticated(nextAuth);

      if (!wasAuth && nextAuth) {
        // Fresh login always lands on the two-card Hub (SLT / HoD)
        setSection('hub');
        try {
          if (window.location.hash !== '#/hub') {
            window.history.replaceState(null, '', '#/hub');
          }
        } catch {
          // Ignore history restriction in sandboxed iframes
        }
      } else if (wasAuth && !nextAuth) {
        // Sign out clears SLT in-memory state by remounting the SLT workspace
        setSection('hub');
        setSessionEpoch(n => n + 1);
      }
    };

    const onHashChange = () => {
      const parsed = parseSectionFromHash(window.location.hash);
      if (canAccessSection(userRole, parsed)) {
        setSection(parsed);
      }
    };

    window.addEventListener('csd-auth-change', onAuthChange);
    window.addEventListener('hashchange', onHashChange);
    return () => {
      window.removeEventListener('csd-auth-change', onAuthChange);
      window.removeEventListener('hashchange', onHashChange);
    };
  }, [userRole]);

  const handleNavigate = useCallback(
    (next: AppSection) => {
      if (!canAccessSection(userRole, next)) return;
      setSection(next);
      try {
        window.history.replaceState(null, '', `#/${next}`);
      } catch {
        // Ignore history restriction in sandboxed iframes
      }
      window.scrollTo({ top: 0, behavior: 'auto' });
    },
    [userRole]
  );

  const handleLogout = useCallback(() => {
    const hodLogoutBtn = document.getElementById('btn-trust-logout');
    if (hodLogoutBtn) {
      hodLogoutBtn.click();
    } else {
      try {
        sessionStorage.removeItem(SESSION_AUTH_KEY);
      } catch {
        // ignore
      }
      window.dispatchEvent(new CustomEvent('csd-auth-change', { detail: { authenticated: false } }));
    }
  }, []);

  return (
    <>
      {isAuthenticated && (
        <TopSectionSwitcher
          activeSection={section}
          role={userRole}
          onNavigate={handleNavigate}
          onLogout={handleLogout}
        />
      )}

      {isAuthenticated && section === 'hub' && (
        <LandingHub role={userRole} onSelectSection={handleNavigate} />
      )}

      {isAuthenticated && (
        <div
          id="slt-workspace-root"
          style={{ display: section === 'slt' ? 'block' : 'none' }}
          aria-hidden={section !== 'slt'}
        >
          <SltDashboard key={sessionEpoch} />
        </div>
      )}

      {/* Existing HoD application (includes login screen when unauthenticated). Kept mounted & untouched. */}
      <div
        id="dashboard-root"
        style={{ display: !isAuthenticated || section === 'hod' ? 'block' : 'none' }}
        aria-hidden={isAuthenticated && section !== 'hod'}
        dangerouslySetInnerHTML={{ __html: dashboardMarkup }}
      />
    </>
  );
}
