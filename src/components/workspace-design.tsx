import { useState, type ReactNode } from "react";
import type { User } from "@supabase/supabase-js";
import {
  Activity,
  ArrowRight,
  ArrowUpRight,
  BarChart3,
  CalendarDays,
  ChevronRight,
  Database,
  FileSpreadsheet,
  FileText,
  History,
  Home,
  LifeBuoy,
  Plus,
  Settings,
  ShieldCheck,
  TableProperties,
  Upload,
  Users,
  PieChart,
  AlertTriangle,
  Menu,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { Avatar, AvatarFallback, AvatarImage } from "@/components/ui/avatar";

export type WorkspaceModule =
  | "monthly-report"
  | "daily-report"
  | "doctor-coverage"
  | "doctor-frequency"
  | "duplicate-doctor-visit"
  | "monthly-planned"
  | "custom-report"
  | "avg-per-day"
  | "help-support"
  | "history"
  | "profile"
  | null;

const REPORT_TOOLS = [
  {
    id: "daily-report" as const,
    title: "Daily Report",
    text: "Turn call logs into a complete daily report.",
    format: "Excel workbooks",
    icon: TableProperties,
  },
  {
    id: "monthly-report" as const,
    title: "PDF Monthly Report",
    text: "Match dated PDFs to your member workbook.",
    format: "PDF + Excel",
    icon: FileSpreadsheet,
  },
  {
    id: "doctor-coverage" as const,
    title: "Doctor Coverage",
    text: "See doctor reach and coverage by employee.",
    format: "Coverage analysis",
    icon: Users,
  },
  {
    id: "doctor-frequency" as const,
    title: "Doctor Frequency",
    text: "Check monthly visit counts and gaps between visits.",
    format: "Excel workbooks",
    icon: CalendarDays,
  },
  {
    id: "duplicate-doctor-visit" as const,
    title: "Duplicate Doctor Visit",
    text: "Find doctors visited by different MIO employees.",
    format: "Excel workbook",
    icon: Users,
  },
  {
    id: "monthly-planned" as const,
    title: "Monthly Planned Summary",
    text: "Review planned activity and daily averages.",
    format: "Planning workbooks",
    icon: CalendarDays,
  },
  {
    id: "custom-report" as const,
    title: "EMPLOYES WISE REPORT",
    text: "Bring monthly workbook activity into focus.",
    format: "Monthly analysis",
    icon: PieChart,
  },
  {
    id: "avg-per-day" as const,
    title: "Avg Per Day",
    text: "Calculate daily averages using employee IDs.",
    format: "Employee matching",
    icon: BarChart3,
  },
];

const SIDEBAR_REPORT_ORDER = [
  "daily-report",
  "monthly-planned",
  "doctor-coverage",
  "doctor-frequency",
  "duplicate-doctor-visit",
  "avg-per-day",
  "custom-report",
  "monthly-report",
] as const;
const REPORT_TOOLS_BY_ID = new Map(REPORT_TOOLS.map((tool) => [tool.id, tool]));

function WorkspaceAvatar({ name, photo }: { name: string; photo: string | null }) {
  const initials = name
    .split(/\s+/)
    .slice(0, 2)
    .map((word) => word[0])
    .join("")
    .toUpperCase();
  return (
    <Avatar className="h-9 w-9">
      <AvatarImage src={photo || undefined} alt="" />
      <AvatarFallback className="bg-accent text-xs font-semibold text-accent-foreground">
        {initials}
      </AvatarFallback>
    </Avatar>
  );
}

export function WorkspaceShell({
  activeModule,
  user,
  displayName,
  profilePhoto,
  onNavigate,
  onOpenHistory,
  children,
}: {
  activeModule: WorkspaceModule;
  user: User;
  displayName: string;
  profilePhoto: string | null;
  onNavigate: (module: WorkspaceModule) => void;
  onOpenHistory: () => void;
  children: ReactNode;
}) {
  const [menuOpen, setMenuOpen] = useState(false);
  const title =
    REPORT_TOOLS.find((tool) => tool.id === activeModule)?.title ??
    (activeModule === "history"
      ? "Report history"
      : activeModule === "profile"
        ? "Account settings"
        : activeModule === "help-support"
          ? "Help & support"
          : "Overview");
  const navButton = (
    id: WorkspaceModule,
    label: string,
    icon: ReactNode,
    onClick?: () => void,
    extraClass = "",
  ) => (
    <button
      key={id || "overview"}
      type="button"
      onClick={() => {
        setMenuOpen(false);
        if (onClick) onClick();
        else onNavigate(id);
      }}
      aria-current={activeModule === id ? "page" : undefined}
      className={
        "neuro-nav-item flex min-h-11 min-w-0 shrink-0 items-center gap-2.5 rounded-lg px-3 py-2.5 text-left text-sm lg:w-full " +
        (activeModule === id ? "is-active font-semibold " : "font-medium ") +
        extraClass
      }
    >
      <span className="flex h-5 w-5 shrink-0 items-center justify-center [&_svg]:h-[18px] [&_svg]:w-[18px]">
        {icon}
      </span>
      <span>{label}</span>
    </button>
  );
  return (
    <div className="min-h-screen bg-background text-foreground">
      <a href="#workspace-content" className="skip-link">
        Skip to workspace
      </a>
      <aside
        className="neuro-sidebar app-sidebar fixed z-40 flex overflow-hidden min-h-0 flex-col p-3"
        onKeyDown={(event) => {
          if (menuOpen && event.key === "Escape") {
            setMenuOpen(false);
            document.getElementById("workspace-menu-toggle")?.focus();
          }
        }}
      >
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => {
              setMenuOpen(false);
              onNavigate(null);
            }}
            className="neuro-brand flex min-w-0 flex-1 items-center gap-3 rounded-lg px-2 py-4 text-left"
          >
            <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-primary text-primary-foreground">
              <Activity className="h-5 w-5" />
            </span>
            <span className="min-w-0">
              <span className="block text-sm font-bold tracking-tight">Reporting Management</span>
              <span className="mt-0.5 block text-xs text-muted-foreground">
                Field reporting workspace
              </span>
            </span>
          </button>
          <Button
            id="workspace-menu-toggle"
            type="button"
            variant="ghost"
            size="icon"
            className="shrink-0 lg:hidden"
            aria-label={menuOpen ? "Close navigation" : "Open navigation"}
            aria-expanded={menuOpen}
            aria-controls="workspace-navigation"
            onClick={() => setMenuOpen((open) => !open)}
          >
            {menuOpen ? <X /> : <Menu />}
          </Button>
        </div>
        <nav
          id="workspace-navigation"
          aria-label="Main navigation"
          className={
            "app-sidebar-nav min-h-0 gap-1 lg:flex lg:flex-1 lg:flex-col lg:overflow-y-auto " +
            (menuOpen
              ? "grid grid-cols-2 border-t border-border pt-3 lg:border-0 lg:pt-0"
              : "hidden")
          }
        >
          <div className="nav-section">Workspace</div>
          {navButton(null, "Overview", <Home />)}
          <div className="nav-section">Reporting tools</div>
          {SIDEBAR_REPORT_ORDER.map((id) => {
            const tool = REPORT_TOOLS_BY_ID.get(id);
            return tool && navButton(tool.id, tool.title, <tool.icon />);
          })}
          <div className="nav-section">Manage</div>
          {navButton("history", "Report history", <History />, onOpenHistory)}
          {navButton("help-support", "Help & support", <LifeBuoy />)}
          {navButton("profile", "Settings", <Settings />, undefined, "lg:hidden")}
        </nav>
        <div className="mt-4 hidden border-t border-border pt-3 lg:block">
          <button
            type="button"
            onClick={() => onNavigate("profile")}
            className={
              "neuro-user flex w-full items-center gap-3 rounded-lg p-2.5 text-left " +
              (activeModule === "profile" ? "is-active" : "")
            }
          >
            <WorkspaceAvatar name={displayName} photo={profilePhoto} />
            <span className="min-w-0 flex-1">
              <span className="block truncate text-sm font-semibold text-foreground">
                {displayName}
              </span>
              <span className="block text-xs text-muted-foreground">Account settings</span>
            </span>
            <Settings className="h-4 w-4 shrink-0" />
          </button>
        </div>
      </aside>
      <div className="app-content">
        <header className="app-topbar">
          <div className="flex min-w-0 items-center gap-2 text-sm">
            <span className="hidden text-muted-foreground sm:inline">Workspace</span>
            <ChevronRight className="hidden h-3.5 w-3.5 text-muted-foreground sm:block" />
            <span className="truncate font-semibold">{title}</span>
          </div>
          <button
            type="button"
            onClick={() => onNavigate("profile")}
            className="flex min-h-11 shrink-0 items-center gap-2 rounded-lg px-2 text-sm"
            aria-label={"Open account settings for " + (displayName || user.email)}
          >
            <span className="hidden max-w-48 truncate text-muted-foreground md:inline">
              {displayName}
            </span>
            <WorkspaceAvatar name={displayName} photo={profilePhoto} />
          </button>
        </header>
        <div id="workspace-content" tabIndex={-1} className="app-page">
          {children}
        </div>
      </div>
    </div>
  );
}

export function WorkflowRail() {
  return (
    <div className="workflow-rail" aria-label="Upload files, match employees, export report">
      <div className="workflow-node">
        <span>
          <Upload className="h-5 w-5" />
        </span>
        Upload
      </div>
      <span className="workflow-connector" />
      <div className="workflow-node">
        <span>
          <Users className="h-5 w-5" />
        </span>
        Match
      </div>
      <span className="workflow-connector" />
      <div className="workflow-node">
        <span>
          <FileSpreadsheet className="h-5 w-5" />
        </span>
        Export
      </div>
    </div>
  );
}

interface HistoryEntry {
  id: string;
  fileName: string;
  createdAt: string;
  reportType?: string;
  pdfCount: number;
  totalEmployees: number;
  matchedEmployees: number;
}

export function ReportingDashboard({
  historyItems,
  historyLoading,
  historyError,
  onRetry,
  onNavigate,
  onOpenHistory,
}: {
  historyItems: HistoryEntry[];
  historyLoading: boolean;
  historyError: string | null;
  onRetry: () => void;
  onNavigate: (module: WorkspaceModule) => void;
  onOpenHistory: () => void;
}) {
  const totalEmployees = historyItems.reduce((sum, item) => sum + item.totalEmployees, 0);
  const totalMatched = historyItems.reduce((sum, item) => sum + item.matchedEmployees, 0);
  const totalFiles = historyItems.reduce((sum, item) => sum + Math.max(item.pdfCount, 1), 0);
  const reviewQueue = Math.max(0, totalEmployees - totalMatched);
  const matchRate = totalEmployees ? Math.round((totalMatched / totalEmployees) * 100) : 0;
  const metrics = [
    {
      label: "Saved reports",
      value: historyItems.length.toLocaleString(),
      hint: "Available in report history",
      icon: FileText,
    },
    {
      label: "Matched employees",
      value: totalMatched.toLocaleString(),
      hint: "Across " + totalEmployees.toLocaleString() + " report rows",
      icon: Users,
    },
    {
      label: "Files processed",
      value: totalFiles.toLocaleString(),
      hint: "Sources in saved reports",
      icon: Database,
    },
    {
      label: "Rows to review",
      value: totalEmployees ? reviewQueue.toLocaleString() : "—",
      hint: totalEmployees ? "Unmatched employee rows" : "Available after your first report",
      icon: AlertTriangle,
    },
  ];
  return (
    <main className="dashboard-home">
      <section className="dashboard-heading">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight sm:text-3xl">
            Your reporting workspace
          </h1>
          <p className="mt-2 text-sm leading-6 text-muted-foreground">
            Prepare reports, track matching, and keep your team's files in one place.
          </p>
        </div>
        <div className="dashboard-actions">
          <Button variant="outline" onClick={() => onNavigate("help-support")}>
            <LifeBuoy />
            Help &amp; support
          </Button>
          <Button onClick={() => onNavigate("daily-report")}>
            <Plus />
            Create daily report
          </Button>
        </div>
      </section>
      <section
        aria-label="Reporting statistics"
        aria-busy={historyLoading}
        className="dashboard-metrics"
      >
        {metrics.map((metric) => (
          <div key={metric.label} className="dashboard-metric">
            <div className="mb-3 flex items-center justify-between gap-2">
              <span className="text-xs font-medium text-muted-foreground">{metric.label}</span>
              <metric.icon className="h-4 w-4 shrink-0 text-primary" />
            </div>
            <div className="dashboard-metric-value">{historyLoading ? "…" : metric.value}</div>
            <div className="mt-2 text-xs leading-5 text-muted-foreground">{metric.hint}</div>
          </div>
        ))}
      </section>
      <section aria-labelledby="report-tools-heading">
        <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 id="report-tools-heading" className="text-lg font-semibold tracking-tight">
              Create a report
            </h2>
            <p className="mt-1 text-sm text-muted-foreground">
              Choose the workflow that fits your source files.
            </p>
          </div>
          <span className="text-xs text-muted-foreground">6 reporting tools</span>
        </div>
        <div className="dashboard-tools">
          {REPORT_TOOLS.map((tool) => (
            <button
              key={tool.id}
              type="button"
              onClick={() => onNavigate(tool.id)}
              className="workflow-tool group"
            >
              <span className="workflow-tool-top">
                <span className="tool-icon">
                  <tool.icon />
                </span>
                <span className="workflow-format">{tool.format}</span>
              </span>
              <span className="workflow-tool-title">
                {tool.title}
                <ArrowUpRight className="workflow-mobile-arrow" />
              </span>
              <span className="workflow-tool-description">{tool.text}</span>
              <span className="workflow-tool-footer">
                Open workflow
                <ArrowUpRight className="h-4 w-4" />
              </span>
            </button>
          ))}
        </div>
      </section>
      <div className="dashboard-bottom">
        <section className="neuro-panel overflow-hidden" aria-labelledby="recent-reports-heading">
          <div className="flex items-center justify-between gap-3 border-b border-border px-5 py-4">
            <h2 id="recent-reports-heading" className="font-semibold">
              Recent reports
            </h2>
            <Button variant="ghost" size="sm" onClick={onOpenHistory}>
              View history
              <ArrowRight />
            </Button>
          </div>
          {historyLoading ? (
            <div className="space-y-4 p-5" role="status" aria-label="Loading reports">
              {[1, 2, 3].map((n) => (
                <div key={n} className="h-12 animate-pulse rounded-md bg-muted" />
              ))}
            </div>
          ) : historyError ? (
            <div role="alert" className="px-5 py-8">
              <div className="flex items-start gap-3 text-sm text-destructive">
                <AlertTriangle className="mt-0.5 h-5 w-5 shrink-0" />
                <p>{historyError}</p>
              </div>
              <Button variant="outline" className="mt-4" onClick={onRetry}>
                Try again
              </Button>
            </div>
          ) : historyItems.length ? (
            <div className="divide-y divide-border">
              {historyItems.slice(0, 5).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={onOpenHistory}
                  className="flex min-h-20 w-full items-center gap-3 px-5 py-4 text-left transition-colors hover:bg-muted/50"
                >
                  <span className="tool-icon !h-9 !w-9">
                    <FileSpreadsheet />
                  </span>
                  <span className="min-w-0 flex-1">
                    <span className="block truncate text-sm font-semibold" title={item.fileName}>
                      {item.fileName}
                    </span>
                    <span className="mt-1 block text-xs text-muted-foreground">
                      {new Date(item.createdAt).toLocaleDateString(undefined, {
                        month: "short",
                        day: "numeric",
                        year: "numeric",
                      })}{" "}
                      · {item.reportType || "Report"}
                    </span>
                  </span>
                  <span className="hidden shrink-0 text-right text-xs sm:block">
                    <span className="block font-semibold">
                      {item.matchedEmployees}/{item.totalEmployees}
                    </span>
                    <span className="mt-1 block text-muted-foreground">rows matched</span>
                  </span>
                  <ChevronRight className="h-4 w-4 shrink-0 text-muted-foreground" />
                </button>
              ))}
            </div>
          ) : (
            <div className="flex flex-col items-center px-5 py-7 text-center">
              <span className="tool-icon mb-4">
                <History />
              </span>
              <h3 className="text-sm font-semibold">Your report history starts here</h3>
              <p className="mt-2 max-w-xs text-sm leading-6 text-muted-foreground">
                Generated reports will appear here so you can preview and download them again.
              </p>
              <Button variant="outline" className="mt-5" onClick={() => onNavigate("daily-report")}>
                Create your first report
              </Button>
            </div>
          )}
        </section>
        <section className="neuro-panel p-5" aria-labelledby="matching-heading">
          <div className="flex items-center gap-2">
            <ShieldCheck className="h-4 w-4 text-primary" />
            <h2 id="matching-heading" className="font-semibold">
              Matching quality
            </h2>
          </div>
          <div className="matching-summary">
            <span className="matching-value">
              {historyLoading ? "\u2026" : totalEmployees ? matchRate + "%" : "\u2014"}
            </span>
            <span className="text-sm text-muted-foreground">
              {totalEmployees ? "Employee rows matched" : "Awaiting your first report"}
            </span>
          </div>
          <div
            className="matching-track"
            role={totalEmployees ? "meter" : undefined}
            aria-label="Employee matching rate"
            aria-valuemin={totalEmployees ? 0 : undefined}
            aria-valuemax={totalEmployees ? 100 : undefined}
            aria-valuenow={totalEmployees ? Math.min(100, Math.max(0, matchRate)) : undefined}
          >
            <span style={{ width: Math.min(100, Math.max(0, matchRate)) + "%" }} />
          </div>
          <div className="matching-details">
            <div>
              <span>Matched rows</span>
              <strong>
                {historyLoading
                  ? "\u2026"
                  : totalEmployees
                    ? totalMatched.toLocaleString()
                    : "\u2014"}
              </strong>
            </div>
            <div>
              <span>Needs review</span>
              <strong>
                {historyLoading
                  ? "\u2026"
                  : totalEmployees
                    ? reviewQueue.toLocaleString()
                    : "\u2014"}
              </strong>
            </div>
          </div>
          <p className="mt-4 text-xs leading-5 text-muted-foreground">
            {historyError
              ? "Reload report history to see matching results."
              : totalEmployees
                ? "Based on " +
                  totalEmployees.toLocaleString() +
                  " employee rows in your saved reports."
                : "Matching results appear after you generate and save a report."}
          </p>
          <div className="mt-5 border-t border-border pt-4">
            <button
              type="button"
              onClick={() => onNavigate("help-support")}
              className="flex min-h-11 w-full items-center justify-between gap-2 text-left text-sm font-medium text-primary"
            >
              <span className="flex items-center gap-2">
                <LifeBuoy className="h-4 w-4 shrink-0" />
                Need a hand getting started?
              </span>
              <ChevronRight className="h-4 w-4 shrink-0" />
            </button>
          </div>
        </section>
      </div>
    </main>
  );
}

export function AuthStory() {
  return (
    <aside className="auth-story" aria-label="About Reporting Management">
      <div className="flex items-center gap-3">
        <span className="flex h-10 w-10 items-center justify-center rounded-xl bg-primary text-primary-foreground">
          <Activity className="h-5 w-5" />
        </span>
        <div>
          <div className="text-base font-semibold tracking-tight">Reporting Management</div>
          <div className="mt-0.5 text-xs text-[var(--ink-muted)]">Built for field reporting</div>
        </div>
      </div>
      <div className="auth-story-content">
        <div className="mb-6 inline-flex items-center gap-2 rounded-full border border-white/20 px-3 py-1.5 text-xs text-[var(--ink-muted)]">
          <FileSpreadsheet className="h-3.5 w-3.5" />
          Less manual work. More clarity.
        </div>
        <h2 className="text-4xl font-semibold leading-tight tracking-tight xl:text-5xl">
          Every report.
          <br />A clearer picture.
        </h2>
        <p className="mb-10 mt-5 max-w-sm text-base leading-7 text-[var(--ink-muted)]">
          Bring daily activity, doctor coverage, and monthly performance into one organized
          reporting workspace.
        </p>
        <WorkflowRail />
      </div>
      <div className="auth-story-footer flex items-center gap-2 border-t border-white/15 pt-6 text-xs text-[var(--ink-muted)]">
        <ShieldCheck className="h-4 w-4" />
        Account-based access. Organized report history.
      </div>
    </aside>
  );
}
