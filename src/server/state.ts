import fs from 'node:fs/promises';
import path from 'node:path';

export interface RecentFileEntry {
  path: string;
  name: string;
  kind: string;
  lastOpenedAt: number;
}

export interface BookmarkEntry {
  path: string;
  name: string;
  kind: string;
  addedAt: number;
}

export interface FilePrefs {
  page?: number;
  zoom?: number;
  fitMode?: 'width' | 'custom';
  sheet?: string;
  scrollY?: number;
}

export interface PersistedTabEntry {
  path: string;
  mode?: 'print' | 'edit' | 'compare';
  sheet?: string;
}

export interface PersistedScopeSession {
  tabs: PersistedTabEntry[];
  activePath?: string;
  updatedAt: number;
}

export interface ViewerSettings {
  restartBehavior: 'restore' | 'clean';
}

export interface ViewerState {
  recentFiles: RecentFileEntry[];
  bookmarks: BookmarkEntry[];
  lastRootDir?: string;
  filePrefs: Record<string, FilePrefs>;
  settings: ViewerSettings;
  openTabsByScope: Record<string, PersistedScopeSession>;
}

const MAX_RECENT = 30;
const MAX_BOOKMARKS = 100;
const MAX_PREFS = 200;
const MAX_SCOPES = 30;
const MAX_TABS_PER_SCOPE = 15;

function normalizeSettings(raw: unknown): ViewerSettings {
  const rb = (raw as { restartBehavior?: unknown } | null)?.restartBehavior;
  return {
    restartBehavior: rb === 'clean' ? 'clean' : 'restore',
  };
}

function normalizeOpenTabsByScope(raw: unknown): Record<string, PersistedScopeSession> {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
    return {};
  }
  const normalized: Array<[string, PersistedScopeSession]> = [];
  for (const [scopeKey, rawSession] of Object.entries(raw as Record<string, unknown>)) {
    if (!scopeKey || !rawSession || typeof rawSession !== 'object' || Array.isArray(rawSession)) {
      continue;
    }
    const sessObj = rawSession as { tabs?: unknown; activePath?: unknown; updatedAt?: unknown };
    const rawTabs = Array.isArray(sessObj.tabs) ? sessObj.tabs : [];
    const seenKeys = new Set<string>();
    const tabs: PersistedTabEntry[] = [];
    for (const item of rawTabs) {
      if (!item || typeof item !== 'object') continue;
      const tabObj = item as { path?: unknown; mode?: unknown; sheet?: unknown };
      if (typeof tabObj.path !== 'string' || !tabObj.path.trim()) continue;
      const cleanPath = tabObj.path.trim();
      const key = normalizePathKey(cleanPath);
      if (seenKeys.has(key)) continue;
      seenKeys.add(key);
      const mode =
        tabObj.mode === 'print' || tabObj.mode === 'edit' || tabObj.mode === 'compare'
          ? tabObj.mode
          : undefined;
      const sheet = typeof tabObj.sheet === 'string' && tabObj.sheet.trim() ? tabObj.sheet.trim() : undefined;
      tabs.push({
        path: cleanPath,
        ...(mode ? { mode } : {}),
        ...(sheet ? { sheet } : {}),
      });
      if (tabs.length >= MAX_TABS_PER_SCOPE) break;
    }

    let activePath: string | undefined;
    if (typeof sessObj.activePath === 'string' && sessObj.activePath.trim()) {
      const activeKey = normalizePathKey(sessObj.activePath.trim());
      const matched = tabs.find((t) => normalizePathKey(t.path) === activeKey);
      if (matched) {
        activePath = matched.path;
      }
    }
    if (!activePath && tabs.length > 0) {
      activePath = tabs[0].path;
    }

    const updatedAt =
      typeof sessObj.updatedAt === 'number' && Number.isFinite(sessObj.updatedAt)
        ? sessObj.updatedAt
        : Date.now();

    normalized.push([
      scopeKey,
      {
        tabs,
        ...(activePath ? { activePath } : {}),
        updatedAt,
      },
    ]);
  }

  if (normalized.length > MAX_SCOPES) {
    normalized.sort((a, b) => b[1].updatedAt - a[1].updatedAt);
    normalized.length = MAX_SCOPES;
  }

  return Object.fromEntries(normalized);
}

function emptyState(): ViewerState {
  return {
    recentFiles: [],
    bookmarks: [],
    filePrefs: {},
    settings: { restartBehavior: 'restore' },
    openTabsByScope: {},
  };
}

export class StateStore {
  private readonly filePath: string;
  private cached: ViewerState | null = null;
  private cachedMtimeMs: number | null = null;

  constructor(dataDir: string) {
    this.filePath = path.join(dataDir, 'state.json');
  }

  async load(): Promise<ViewerState> {
    let statMtime: number | null = null;
    try {
      const st = await fs.stat(this.filePath);
      statMtime = st.mtimeMs;
    } catch {
      if (this.cached && this.cachedMtimeMs === null) {
        return this.cached;
      }
      this.cached = emptyState();
      this.cachedMtimeMs = null;
      return this.cached;
    }

    if (this.cached && this.cachedMtimeMs === statMtime) {
      return this.cached;
    }

    try {
      const raw = await fs.readFile(this.filePath, 'utf-8');
      const parsed = JSON.parse(raw) as Partial<ViewerState>;
      this.cached = {
        recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles.slice(0, MAX_RECENT) : [],
        bookmarks: Array.isArray(parsed.bookmarks) ? parsed.bookmarks.slice(0, MAX_BOOKMARKS) : [],
        lastRootDir: typeof parsed.lastRootDir === 'string' ? parsed.lastRootDir : undefined,
        filePrefs: parsed.filePrefs && typeof parsed.filePrefs === 'object' ? parsed.filePrefs : {},
        settings: normalizeSettings(parsed.settings),
        openTabsByScope: normalizeOpenTabsByScope(parsed.openTabsByScope),
      };
      this.cachedMtimeMs = statMtime;
    } catch {
      this.cached = emptyState();
      this.cachedMtimeMs = null;
    }
    return this.cached;
  }

  async save(
    next: Partial<ViewerState>,
    opts: { replaceFilePrefs?: boolean; replaceOpenTabsByScope?: boolean } = {},
  ): Promise<ViewerState> {
    const current = await this.load();
    const merged: ViewerState = {
      recentFiles: Array.isArray(next.recentFiles) ? next.recentFiles.slice(0, MAX_RECENT) : current.recentFiles,
      bookmarks: Array.isArray(next.bookmarks) ? next.bookmarks.slice(0, MAX_BOOKMARKS) : current.bookmarks,
      lastRootDir: next.lastRootDir !== undefined ? next.lastRootDir : current.lastRootDir,
      filePrefs: next.filePrefs
        ? (opts.replaceFilePrefs ? { ...next.filePrefs } : { ...current.filePrefs, ...next.filePrefs })
        : current.filePrefs,
      settings: next.settings ? normalizeSettings({ ...current.settings, ...next.settings }) : current.settings,
      openTabsByScope: next.openTabsByScope
        ? normalizeOpenTabsByScope(
            opts.replaceOpenTabsByScope
              ? next.openTabsByScope
              : { ...current.openTabsByScope, ...next.openTabsByScope },
          )
        : current.openTabsByScope,
    };

    const prefEntries = Object.entries(merged.filePrefs);
    if (prefEntries.length > MAX_PREFS) {
      merged.filePrefs = Object.fromEntries(prefEntries.slice(-MAX_PREFS));
    }

    await this.writeAtomic(merged);
    this.cached = merged;
    try {
      const st = await fs.stat(this.filePath);
      this.cachedMtimeMs = st.mtimeMs;
    } catch {
      this.cachedMtimeMs = null;
    }
    return merged;
  }

  async recordOpened(file: { path: string; name: string; kind: string }, prefsPatch?: FilePrefs): Promise<ViewerState> {
    const current = await this.load();
    const key = normalizePathKey(file.path);
    const filteredRecent = current.recentFiles.filter((r) => normalizePathKey(r.path) !== key);
    const recentFiles: RecentFileEntry[] = [
      { path: file.path, name: file.name, kind: file.kind, lastOpenedAt: Date.now() },
      ...filteredRecent,
    ].slice(0, MAX_RECENT);

    const filePrefs = { ...current.filePrefs };
    if (prefsPatch) {
      filePrefs[file.path] = { ...filePrefs[file.path], ...prefsPatch };
    }

    return this.save({ recentFiles, filePrefs });
  }

  async pruneMissingRecentFiles(): Promise<{
    state: ViewerState;
    removedPaths: string[];
    removedScopePaths: string[];
  }> {
    const current = await this.load();
    const uniquePaths = new Map<string, string>();
    for (const entry of current.recentFiles) {
      const k = normalizePathKey(entry.path);
      if (!uniquePaths.has(k)) uniquePaths.set(k, entry.path);
    }
    for (const session of Object.values(current.openTabsByScope)) {
      for (const tab of session.tabs) {
        const k = normalizePathKey(tab.path);
        if (!uniquePaths.has(k)) uniquePaths.set(k, tab.path);
      }
    }

    if (uniquePaths.size === 0) {
      return { state: current, removedPaths: [], removedScopePaths: [] };
    }

    const existsEntries = await Promise.all(
      Array.from(uniquePaths.entries()).map(async ([key, filePath]) => {
        try {
          const st = await fs.stat(filePath);
          return [key, st.isFile()] as const;
        } catch {
          return [key, false] as const;
        }
      }),
    );
    const existsMap = new Map<string, boolean>(existsEntries);

    const kept: RecentFileEntry[] = [];
    const removedPaths: string[] = [];
    const removedKeys = new Set<string>();
    for (const entry of current.recentFiles) {
      const k = normalizePathKey(entry.path);
      if (existsMap.get(k)) {
        kept.push(entry);
      } else {
        removedPaths.push(entry.path);
        removedKeys.add(k);
      }
    }

    const removedScopePaths: string[] = [];
    let scopeChanged = false;
    const nextScopes: Record<string, PersistedScopeSession> = {};
    for (const [scopeKey, session] of Object.entries(current.openTabsByScope)) {
      const keptTabs: PersistedTabEntry[] = [];
      let thisScopeChanged = false;
      for (const tab of session.tabs) {
        const k = normalizePathKey(tab.path);
        if (existsMap.get(k)) {
          keptTabs.push(tab);
        } else {
          removedScopePaths.push(tab.path);
          thisScopeChanged = true;
        }
      }
      let nextActive: string | undefined;
      if (session.activePath) {
        const activeKey = normalizePathKey(session.activePath);
        const match = keptTabs.find((t) => normalizePathKey(t.path) === activeKey);
        nextActive = match ? match.path : keptTabs[0]?.path;
      } else if (keptTabs.length > 0) {
        nextActive = keptTabs[0].path;
      }
      if (nextActive !== session.activePath) {
        thisScopeChanged = true;
      }
      if (thisScopeChanged) {
        scopeChanged = true;
      }
      nextScopes[scopeKey] = {
        tabs: keptTabs,
        ...(nextActive ? { activePath: nextActive } : {}),
        updatedAt: thisScopeChanged ? Date.now() : session.updatedAt,
      };
    }

    if (removedPaths.length === 0 && !scopeChanged) {
      return { state: current, removedPaths: [], removedScopePaths: [] };
    }

    let nextPrefs: Record<string, FilePrefs> | undefined;
    if (removedPaths.length > 0) {
      const bookmarkKeys = new Set(current.bookmarks.map((b) => normalizePathKey(b.path)));
      nextPrefs = {};
      for (const [k, v] of Object.entries(current.filePrefs)) {
        const nk = normalizePathKey(k);
        if (!removedKeys.has(nk) || bookmarkKeys.has(nk)) {
          nextPrefs[k] = v;
        }
      }
    }

    const saved = await this.save(
      {
        ...(removedPaths.length > 0 ? { recentFiles: kept, filePrefs: nextPrefs } : {}),
        ...(scopeChanged ? { openTabsByScope: nextScopes } : {}),
      },
      {
        replaceFilePrefs: removedPaths.length > 0,
        replaceOpenTabsByScope: scopeChanged,
      },
    );
    return { state: saved, removedPaths, removedScopePaths };
  }

  async removeRecentFile(filePath: string): Promise<ViewerState> {
    const current = await this.load();
    const key = normalizePathKey(filePath);
    const recentFiles = current.recentFiles.filter((r) => normalizePathKey(r.path) !== key);
    if (recentFiles.length === current.recentFiles.length) {
      return current;
    }
    return this.save({ recentFiles });
  }

  async clearRecentFiles(): Promise<ViewerState> {
    const current = await this.load();
    if (current.recentFiles.length === 0) {
      return current;
    }
    return this.save({ recentFiles: [] });
  }

  private async writeAtomic(state: ViewerState): Promise<void> {
    const dir = path.dirname(this.filePath);
    await fs.mkdir(dir, { recursive: true });
    const tmpPath = `${this.filePath}.${process.pid}.${Date.now()}.tmp`;
    await fs.writeFile(tmpPath, JSON.stringify(state, null, 2), 'utf-8');
    await fs.rename(tmpPath, this.filePath);
  }
}

function normalizePathKey(p: string): string {
  const resolved = path.resolve(p);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}
