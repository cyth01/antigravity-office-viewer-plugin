import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';
import { DatabaseSync } from 'node:sqlite';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  registerAppTool,
  registerAppResource,
  RESOURCE_MIME_TYPE,
} from '@modelcontextprotocol/ext-apps/server';
import { z } from 'zod';

const execFileAsync = promisify(execFile);
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, '..');

function getDataDir() {
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith('--data-dir=')) {
      const val = arg.slice('--data-dir='.length).trim();
      if (val && !val.includes('${PLUGIN_DATA}')) return val;
    }
  }
  return path.join(os.homedir(), '.gemini', 'data', 'office-viewer');
}

function getAppDataDir() {
  if (process.env.ANTIGRAVITY_APP_DATA_DIR) {
    return path.resolve(process.env.ANTIGRAVITY_APP_DATA_DIR);
  }
  return path.join(os.homedir(), '.gemini', 'antigravity');
}

const DATA_DIR = getDataDir();
const APP_DATA_DIR = getAppDataDir();
const BRAIN_ROOT = path.join(APP_DATA_DIR, 'brain');
const ANNOTATIONS_DIR = path.join(APP_DATA_DIR, 'annotations');
const SUMMARIES_DB_PATH = path.join(APP_DATA_DIR, 'conversation_summaries.db');
const RECENT_PATH = path.join(DATA_DIR, 'recent.json');
const CACHE_DIR = path.join(DATA_DIR, 'cache');
const APP_URI = 'ui://office-viewer/app.html';
const MAX_FILE_BYTES = 25 * 1024 * 1024; // 25 MiB

const OFFICE_EXTS = new Map([
  ['.docx', 'word'],
  ['.doc', 'word'],
  ['.xlsx', 'excel'],
  ['.xls', 'excel'],
  ['.xlsm', 'excel'],
  ['.csv', 'excel'],
  ['.tsv', 'excel'],
  ['.ods', 'excel'],
  ['.pptx', 'ppt'],
  ['.ppt', 'ppt'],
]);

const SUPPORTED_EXTENSIONS = Array.from(OFFICE_EXTS.keys());
const EXT_REGEX_GROUP = '(?:docx|doc|xlsx|xls|xlsm|csv|tsv|ods|pptx|ppt)';

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const WIN_OFFICE_PATH_RE = new RegExp(
  `(?:file:\\/\\/\\/)?([A-Za-z]:[\\\\/][^"'\`<>\\r\\n|*?\\t]+?\\.${EXT_REGEX_GROUP})(?=$|[\\s"'\`<>()\\[\\]{},;：，。！？])`,
  'gi'
);
const POSIX_OFFICE_PATH_RE = new RegExp(
  `(?:file:\\/\\/)?(\\/[^"'\`<>\\r\\n|*?\\t]+?\\.${EXT_REGEX_GROUP})(?=$|[\\s"'\`<>()\\[\\]{},;：，。！？])`,
  'gi'
);

function getCategory(ext) {
  return OFFICE_EXTS.get(ext.toLowerCase()) || null;
}

async function ensureDataDirs() {
  await fsp.mkdir(CACHE_DIR, { recursive: true });
}

// ---------- Conversation Discovery & Transcript Document Extraction ----------

function parseWorkspaceUris(raw) {
  if (!raw || typeof raw !== 'string') return '';
  try {
    const arr = JSON.parse(raw);
    if (!Array.isArray(arr) || !arr.length) return '';
    const uri = String(arr[0] || '');
    if (uri.startsWith('file:///')) {
      let p = decodeURIComponent(uri.slice('file:///'.length));
      if (process.platform === 'win32') {
        p = p.replace(/\//g, '\\');
      } else if (!p.startsWith('/')) {
        p = '/' + p;
      }
      return p;
    }
  } catch {
    // ignore
  }
  return '';
}

function readAnnotationMeta(convId) {
  const annPath = path.join(ANNOTATIONS_DIR, `${convId}.pbtxt`);
  try {
    const raw = fs.readFileSync(annPath, 'utf-8');
    let title = '';
    const titleMatch = raw.match(/title:\s*"((?:\\.|[^"\\])*)"/);
    if (titleMatch) {
      try {
        title = JSON.parse(`"${titleMatch[1]}"`);
      } catch {
        title = titleMatch[1];
      }
    }
    let lastViewMs = 0;
    const viewMatch = raw.match(
      /last_user_view_time:\s*\{\s*seconds:\s*(\d+)(?:\s+nanos:\s*(\d+))?/
    );
    if (viewMatch) {
      const sec = Number(viewMatch[1]) * 1000;
      const ms = viewMatch[2] ? Math.floor(Number(viewMatch[2]) / 1e6) : 0;
      lastViewMs = sec + ms;
    }
    return { title, lastViewMs };
  } catch {
    return { title: '', lastViewMs: 0 };
  }
}

function listConversationsFromSummariesDb() {
  if (!fs.existsSync(SUMMARIES_DB_PATH)) return null;
  let db;
  try {
    db = new DatabaseSync(SUMMARIES_DB_PATH, { readOnly: true });
    const rows = db
      .prepare(
        `SELECT conversation_id, title, workspace_uris, project_id, status, last_modified_time
         FROM conversation_summaries
         WHERE parent_conversation_id = ''
         ORDER BY last_modified_time DESC
         LIMIT 40`
      )
      .all();

    return rows.map((r) => {
      const id = String(r.conversation_id || '');
      const projectId = String(r.project_id || '');
      const isProject = Boolean(projectId && projectId !== 'outside-of-project');
      const ann = readAnnotationMeta(id);
      const workspaceDir = parseWorkspaceUris(r.workspace_uris);
      const projectName = isProject && workspaceDir ? path.basename(workspaceDir) : '';
      const updateMs = Date.parse(String(r.last_modified_time || '')) || 0;
      const title = ann.title || String(r.title || '').trim() || id.slice(0, 8);
      return {
        id,
        title,
        projectId,
        projectName,
        isProject,
        workspaceDir,
        runState: String(r.status || ''),
        updateTime: updateMs ? new Date(updateMs).toISOString() : '',
        updateMs,
        lastViewMs: ann.lastViewMs || 0,
      };
    });
  } catch {
    return null;
  } finally {
    if (db) {
      try {
        db.close();
      } catch {
        // ignore
      }
    }
  }
}

async function fetchConversationsFromService() {
  const addr = process.env.ANTIGRAVITY_LS_ADDRESS;
  const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
  if (!addr || !csrf) return null;

  try {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 1800);
    const res = await fetch(
      `http://${addr}/product.v1.ConversationService/ListConversations`,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Connect-Protocol-Version': '1',
          'x-antigravity-csrf-token': csrf,
        },
        body: JSON.stringify({ pageSize: 30, includeArchived: false }),
        signal: controller.signal,
      }
    );
    clearTimeout(timer);
    if (!res.ok) return null;
    const data = await res.json();
    if (!Array.isArray(data.conversations)) return null;
    return data.conversations.map((c) => {
      const projectId = c.metadata?.projectId || '';
      const isProject = Boolean(projectId && projectId !== 'outside-of-project');
      const ann = readAnnotationMeta(c.id);
      const title =
        c.annotations?.title?.trim() ||
        ann.title ||
        c.state?.summary?.trim()?.slice(0, 48) ||
        c.id.slice(0, 8);
      return {
        id: c.id,
        title,
        projectId,
        isProject,
        workspaceDir: '',
        runState: c.state?.runState || '',
        updateTime: c.state?.updateTime || c.metadata?.createTime || '',
        updateMs: Date.parse(c.state?.updateTime || c.metadata?.createTime || '') || 0,
        lastViewMs: ann.lastViewMs || 0,
      };
    });
  } catch {
    return null;
  }
}

function readTitleFromTranscript(transcriptPath) {
  try {
    const fd = fs.openSync(transcriptPath, 'r');
    const buf = Buffer.alloc(16384);
    const bytesRead = fs.readSync(fd, buf, 0, buf.length, 0);
    fs.closeSync(fd);
    const chunk = buf.toString('utf-8', 0, bytesRead);
    const lines = chunk.split('\n');
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const obj = JSON.parse(line);
        if (obj.type === 'USER_INPUT' && typeof obj.content === 'string') {
          const m = obj.content.match(/<USER_REQUEST>\s*([\s\S]*?)\s*<\/USER_REQUEST>/);
          const txt = (m ? m[1] : obj.content).replace(/\s+/g, ' ').trim();
          if (txt) return txt.slice(0, 46);
        }
      } catch {
        // skip truncated last line
      }
    }
  } catch {
    // ignore
  }
  return '';
}

async function listConversationsFromDisk() {
  const results = [];
  try {
    const entries = await fsp.readdir(BRAIN_ROOT, { withFileTypes: true });
    for (const d of entries) {
      if (!d.isDirectory() || !UUID_RE.test(d.name)) continue;
      const brainDir = path.join(BRAIN_ROOT, d.name);
      const tPath = path.join(brainDir, '.system_generated', 'logs', 'transcript.jsonl');
      let updateMs = 0;
      let updateTime = '';
      const ann = readAnnotationMeta(d.name);
      let title = ann.title;
      try {
        const st = await fsp.stat(tPath);
        updateMs = Math.floor(st.mtimeMs);
        updateTime = st.mtime.toISOString();
        if (!title) title = readTitleFromTranscript(tPath);
      } catch {
        try {
          const st = await fsp.stat(brainDir);
          updateMs = Math.floor(st.mtimeMs);
          updateTime = st.mtime.toISOString();
        } catch {
          continue;
        }
      }
      results.push({
        id: d.name,
        title: title || `对话 ${d.name.slice(0, 8)}`,
        projectId: '',
        isProject: false,
        workspaceDir: '',
        runState: '',
        updateTime,
        updateMs,
        lastViewMs: ann.lastViewMs || 0,
      });
    }
  } catch {
    // ignore
  }
  results.sort((a, b) => b.updateMs - a.updateMs);
  return results.slice(0, 30);
}

async function getConversationList() {
  const fromDb = listConversationsFromSummariesDb();
  const fromService = await fetchConversationsFromService();
  const fromDisk = await listConversationsFromDisk();

  if (fromDb && fromDb.length) {
    const svcMap = new Map((fromService || []).map((c) => [c.id, c]));
    const diskMap = new Map(fromDisk.map((c) => [c.id, c]));
    const merged = fromDb.map((c) => {
      const svc = svcMap.get(c.id);
      const disk = diskMap.get(c.id);
      const updateMs = Math.max(c.updateMs, svc?.updateMs || 0, disk?.updateMs || 0);
      return {
        ...c,
        title: svc?.title || c.title,
        runState: svc?.runState || c.runState,
        updateMs,
        updateTime: updateMs ? new Date(updateMs).toISOString() : c.updateTime,
      };
    });
    merged.sort((a, b) => b.updateMs - a.updateMs);
    return merged.slice(0, 30);
  }

  if (fromService && fromService.length) {
    const diskMap = new Map(fromDisk.map((c) => [c.id, c]));
    const merged = fromService.map((c) => {
      const disk = diskMap.get(c.id);
      const updateMs = Math.max(c.updateMs, disk?.updateMs || 0);
      return {
        ...c,
        updateMs,
        updateTime: updateMs ? new Date(updateMs).toISOString() : c.updateTime,
      };
    });
    merged.sort((a, b) => b.updateMs - a.updateMs);
    return merged.slice(0, 30);
  }

  return fromDisk;
}

const RELEVANT_FILE_TOOLS = new Set([
  'write_file',
  'edit_file',
  'read_file',
  'open_office_file',
  'call_mcp_tool',
]);

function collectConversationStepStrings(obj) {
  const out = [];
  if (!obj || typeof obj !== 'object') return out;

  // 1. User messages & mentions/uploads
  if (obj.type === 'USER_INPUT') {
    if (typeof obj.content === 'string') out.push(obj.content);
    return out;
  }

  // 2. Agent visible replies & explicit file/office tool calls ONLY
  //    (Explicitly skip GENERIC shell stdout dumps and thinking blocks so cross-conversation logs never leak in!)
  if (obj.type === 'PLANNER_RESPONSE') {
    if (typeof obj.content === 'string') out.push(obj.content);
    if (Array.isArray(obj.tool_calls)) {
      for (const tc of obj.tool_calls) {
        if (!tc || !RELEVANT_FILE_TOOLS.has(tc.name)) continue;
        if (tc.name === 'call_mcp_tool') {
          const toolName = String(tc.args?.ToolName || tc.args?.toolName || '');
          if (!toolName.includes('open_office_file')) continue;
        }
        walkStrings(tc.args, out);
      }
    }
    return out;
  }

  return out;
}

function walkStrings(val, out) {
  if (typeof val === 'string') {
    out.push(val);
  } else if (Array.isArray(val)) {
    for (const item of val) walkStrings(item, out);
  } else if (val && typeof val === 'object') {
    for (const v of Object.values(val)) walkStrings(v, out);
  }
}

async function scanBrainSubdirForOffice(dirPath, accMap, depth = 0) {
  if (depth > 2) return;
  try {
    const entries = await fsp.readdir(dirPath, { withFileTypes: true });
    for (const d of entries) {
      if (d.name.startsWith('~$') || d.name === '.system_generated') continue;
      const full = path.join(dirPath, d.name);
      if (d.isDirectory()) {
        await scanBrainSubdirForOffice(full, accMap, depth + 1);
      } else if (d.isFile()) {
        const ext = path.extname(d.name).toLowerCase();
        const category = getCategory(ext);
        if (!category) continue;
        try {
          const st = await fsp.stat(full);
          const resolved = path.resolve(full);
          const key = resolved.toLowerCase();
          if (!accMap.has(key)) {
            accMap.set(key, {
              filePath: resolved,
              fileName: path.basename(resolved),
              ext,
              category,
              size: st.size,
              mtimeMs: Math.floor(st.mtimeMs),
              modifiedAt: st.mtime.toISOString(),
              lastStep: -1,
              lastSeenAt: st.mtime.toISOString(),
              lastSeenMs: Math.floor(st.mtimeMs),
            });
          }
        } catch {
          // skip
        }
      }
    }
  } catch {
    // ignore
  }
}

function inferProjectRoot(docs, brainDir) {
  const normBrain = path.normalize(brainDir).toLowerCase();
  const dirs = [];
  for (const d of docs) {
    const dir = path.dirname(d.filePath);
    if (dir.toLowerCase().startsWith(normBrain)) continue;
    dirs.push(dir);
  }
  if (!dirs.length) return '';

  // Compute common path prefix if multiple folders share a parent (excluding drive root)
  const splitDirs = dirs.map((d) => path.resolve(d).split(path.sep));
  const first = splitDirs[0];
  let commonLen = first.length;
  for (let i = 1; i < splitDirs.length; i++) {
    const cur = splitDirs[i];
    let j = 0;
    while (j < commonLen && j < cur.length && cur[j].toLowerCase() === first[j].toLowerCase()) {
      j++;
    }
    commonLen = j;
  }
  if (commonLen >= 2) {
    return first.slice(0, commonLen).join(path.sep);
  }
  return dirs[0];
}

async function getConversationContext(convId, explicitWorkspaceDir = '') {
  const conversations = await getConversationList();
  let active = null;

  if (convId && UUID_RE.test(convId)) {
    active =
      conversations.find((c) => c.id === convId) || {
        id: convId,
        title: `对话 ${convId.slice(0, 8)}`,
        projectId: '',
        isProject: false,
        updateTime: '',
        updateMs: 0,
      };
  } else if (conversations.length) {
    // Prefer whichever conversation was most recently viewed OR updated (handles both switching tabs and active chatting)
    const sortedByActivity = [...conversations].sort(
      (a, b) =>
        Math.max(b.lastViewMs || 0, b.updateMs || 0) -
        Math.max(a.lastViewMs || 0, a.updateMs || 0)
    );
    active = sortedByActivity[0];
  }

  if (!active) {
    return {
      conversation: null,
      conversations: [],
      docs: [],
      defaultDirectory: getQuickDirs()[0]?.path || os.homedir(),
      projectRoot: '',
      transcriptMtimeMs: 0,
    };
  }

  const brainDir = path.join(BRAIN_ROOT, active.id);
  const transcriptPath = path.join(brainDir, '.system_generated', 'logs', 'transcript.jsonl');
  const map = new Map();
  let transcriptMtimeMs = 0;

  if (fs.existsSync(transcriptPath)) {
    try {
      const tStat = await fsp.stat(transcriptPath);
      transcriptMtimeMs = Math.floor(tStat.mtimeMs);
      const raw = await fsp.readFile(transcriptPath, 'utf-8');
      const lines = raw.split('\n');
      const pathRe = process.platform === 'win32' ? WIN_OFFICE_PATH_RE : POSIX_OFFICE_PATH_RE;

      for (const line of lines) {
        if (!line.trim()) continue;
        let obj;
        try {
          obj = JSON.parse(line);
        } catch {
          continue;
        }

        const strs = collectConversationStepStrings(obj);
        if (!strs.length) continue;
        const stepIdx = typeof obj.step_index === 'number' ? obj.step_index : 0;
        const seenAt = typeof obj.created_at === 'string' ? obj.created_at : '';
        const seenMs = seenAt ? Date.parse(seenAt) || 0 : 0;

        for (const s of strs) {
          if (!/\.(?:docx|doc|xlsx|xls|csv|pptx|ppt)/i.test(s)) continue;
          const cleanStr = s.replace(/\\\\/g, '\\');
          pathRe.lastIndex = 0;
          let m;
          while ((m = pathRe.exec(cleanStr)) !== null) {
            let candidate = m[1];
            try {
              candidate = decodeURIComponent(candidate);
            } catch {
              // keep raw
            }
            if (process.platform === 'win32') {
              candidate = candidate.replace(/\//g, '\\');
            }
            if (candidate.includes('\\n') || candidate.includes('\\r')) continue;

            const resolved = path.resolve(candidate);
            const ext = path.extname(resolved).toLowerCase();
            const category = getCategory(ext);
            if (!category) continue;
            if (path.basename(resolved).startsWith('~$')) continue;

            try {
              const st = fs.statSync(resolved);
              if (!st.isFile()) continue;
              const key = resolved.toLowerCase();
              const prev = map.get(key);
              const effSeenMs = seenMs || Math.floor(st.mtimeMs);
              if (!prev || stepIdx > prev.lastStep || (stepIdx === prev.lastStep && effSeenMs >= prev.lastSeenMs)) {
                map.set(key, {
                  filePath: resolved,
                  fileName: path.basename(resolved),
                  ext,
                  category,
                  size: st.size,
                  mtimeMs: Math.floor(st.mtimeMs),
                  modifiedAt: st.mtime.toISOString(),
                  lastStep: stepIdx,
                  lastSeenAt: seenAt || st.mtime.toISOString(),
                  lastSeenMs: effSeenMs,
                });
              }
            } catch {
              // file no longer exists on disk
            }
          }

          // Also resolve workspace-relative Office paths for project conversations
          if (active.workspaceDir && fs.existsSync(active.workspaceDir)) {
            const relRe =
              /(?:^|[\s"'`(\[])([A-Za-z0-9_\-\u4e00-\u9fa5][^\s"'`<>\r\n|*?\t()[\]]*?\.(?:docx|doc|xlsx|xls|csv|pptx|ppt))(?=$|[\s"'`<>()\[\]{},;：，。！？])/gi;
            let rm;
            while ((rm = relRe.exec(cleanStr)) !== null) {
              const rel = rm[1];
              if (/^[A-Za-z]:/.test(rel) || rel.startsWith('http') || rel.startsWith('file:')) continue;
              const resolved = path.resolve(active.workspaceDir, rel);
              const ext = path.extname(resolved).toLowerCase();
              const category = getCategory(ext);
              if (!category || path.basename(resolved).startsWith('~$')) continue;
              try {
                const st = fs.statSync(resolved);
                if (!st.isFile()) continue;
                const key = resolved.toLowerCase();
                const prev = map.get(key);
                const effSeenMs = seenMs || Math.floor(st.mtimeMs);
                if (!prev || stepIdx > prev.lastStep || (stepIdx === prev.lastStep && effSeenMs >= prev.lastSeenMs)) {
                  map.set(key, {
                    filePath: resolved,
                    fileName: path.basename(resolved),
                    ext,
                    category,
                    size: st.size,
                    mtimeMs: Math.floor(st.mtimeMs),
                    modifiedAt: st.mtime.toISOString(),
                    lastStep: stepIdx,
                    lastSeenAt: seenAt || st.mtime.toISOString(),
                    lastSeenMs: effSeenMs,
                  });
                }
              } catch {
                // not a workspace-relative file
              }
            }
          }
        }
      }
    } catch {
      // ignore transcript read error
    }
  }

  // Also include uploaded/scratch Office files inside this conversation's brain dir
  await scanBrainSubdirForOffice(path.join(brainDir, '.user_uploaded'), map, 0);
  await scanBrainSubdirForOffice(path.join(brainDir, 'scratch'), map, 0);

  // Sort strictly newest first: latest step in conversation -> latest seen timestamp -> latest file mtime
  const docs = Array.from(map.values()).sort((a, b) => {
    if (b.lastStep !== a.lastStep) return b.lastStep - a.lastStep;
    if (b.lastSeenMs !== a.lastSeenMs) return b.lastSeenMs - a.lastSeenMs;
    return b.mtimeMs - a.mtimeMs;
  });

  const cleanExplicitWs =
    explicitWorkspaceDir && fs.existsSync(explicitWorkspaceDir)
      ? path.resolve(explicitWorkspaceDir)
      : active.workspaceDir && fs.existsSync(active.workspaceDir)
        ? path.resolve(active.workspaceDir)
        : '';

  const projectRoot = cleanExplicitWs || inferProjectRoot(docs, brainDir);

  // Default directory for this conversation:
  // 1. Directory of the most recent Office document in this conversation
  // 2. Else explicit project workspace dir
  // 3. Else conversation's brain dir (if exists)
  // 4. Else home/Documents fallback
  let defaultDirectory = '';
  if (docs.length > 0) {
    defaultDirectory = path.dirname(docs[0].filePath);
  } else if (cleanExplicitWs) {
    defaultDirectory = cleanExplicitWs;
  } else if (fs.existsSync(brainDir)) {
    defaultDirectory = brainDir;
  } else {
    defaultDirectory = getQuickDirs()[0]?.path || os.homedir();
  }

  return {
    conversation: {
      ...active,
      brainDir: fs.existsSync(brainDir) ? brainDir : '',
      defaultDirectory,
      projectRoot,
    },
    conversations,
    docs: docs.slice(0, 100),
    defaultDirectory,
    projectRoot,
    transcriptMtimeMs,
  };
}

// ---------- Recent & Quick Dirs ----------

async function readRecent() {
  try {
    const raw = await fsp.readFile(RECENT_PATH, 'utf-8');
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const alive = [];
    for (const item of parsed) {
      if (item && typeof item.filePath === 'string' && fs.existsSync(item.filePath)) {
        alive.push(item);
      }
    }
    return alive.slice(0, 30);
  } catch {
    return [];
  }
}

async function recordRecent(meta) {
  await ensureDataDirs();
  const list = await readRecent();
  const norm = path.normalize(meta.filePath).toLowerCase();
  const filtered = list.filter(
    (item) => path.normalize(item.filePath).toLowerCase() !== norm
  );
  const next = [
    {
      filePath: meta.filePath,
      fileName: meta.fileName,
      ext: meta.ext,
      category: meta.category,
      size: meta.size,
      modifiedAt: meta.modifiedAt,
      openedAt: new Date().toISOString(),
    },
    ...filtered,
  ].slice(0, 30);
  try {
    await fsp.writeFile(RECENT_PATH, JSON.stringify(next, null, 2), 'utf-8');
  } catch {
    // Ignore persistence failure
  }
  return next;
}

async function removeRecent(filePath) {
  await ensureDataDirs();
  if (!filePath) {
    await fsp.writeFile(RECENT_PATH, '[]', 'utf-8').catch(() => {});
    return [];
  }
  const list = await readRecent();
  const norm = path.normalize(filePath).toLowerCase();
  const next = list.filter(
    (item) => path.normalize(item.filePath).toLowerCase() !== norm
  );
  await fsp.writeFile(RECENT_PATH, JSON.stringify(next, null, 2), 'utf-8').catch(() => {});
  return next;
}

function getQuickDirs(convCtx = null) {
  const home = os.homedir();
  const list = [];
  const seen = new Set();

  const pushDir = (label, dirPath, extra = {}) => {
    if (!dirPath) return;
    const resolved = path.resolve(dirPath);
    const key = resolved.toLowerCase();
    if (seen.has(key)) return;
    try {
      if (fs.statSync(resolved).isDirectory()) {
        seen.add(key);
        list.push({ label, path: resolved, ...extra });
      }
    } catch {
      // skip
    }
  };

  if (convCtx?.defaultDirectory) {
    pushDir('对话目录', convCtx.defaultDirectory, { isPrimary: true });
  }
  if (convCtx?.projectRoot) {
    pushDir('项目目录', convCtx.projectRoot, { isPrimary: true });
  }

  pushDir('桌面', path.join(home, 'Desktop'));
  pushDir('文档', path.join(home, 'Documents'));
  pushDir('下载', path.join(home, 'Downloads'));
  pushDir('主目录', home);

  if (process.platform === 'win32') {
    for (let code = 67; code <= 90; code++) {
      const letter = String.fromCharCode(code);
      const root = `${letter}:\\`;
      try {
        if (fs.existsSync(root)) {
          list.push({ label: `${letter}:`, path: root, isDrive: true });
        }
      } catch {
        // skip
      }
    }
  }
  return list;
}

async function getFileMeta(rawPath) {
  const cleaned = rawPath.trim().replace(/^["']|["']$/g, '');
  const resolved = path.resolve(cleaned);
  const stat = await fsp.stat(resolved);
  if (!stat.isFile()) {
    throw new Error(`路径不是文件: ${resolved}`);
  }
  const ext = path.extname(resolved).toLowerCase();
  const category = getCategory(ext);
  if (!category) {
    throw new Error(
      `不支持的文件类型 "${ext || '(无后缀)'}"。支持: .docx, .doc, .xlsx, .xls, .csv, .pptx, .ppt`
    );
  }
  return {
    filePath: resolved,
    fileName: path.basename(resolved),
    ext,
    category,
    size: stat.size,
    modifiedAt: stat.mtime.toISOString(),
    mtimeMs: Math.floor(stat.mtimeMs),
  };
}

function decodeCsvText(buf) {
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(buf.subarray(3));
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(buf);
    } catch {
      return buf.toString('utf-8');
    }
  }
}

async function convertLegacyOffice(meta) {
  await ensureDataDirs();
  const targetExt = meta.ext === '.doc' ? '.docx' : '.pptx';
  const hash = crypto
    .createHash('sha1')
    .update(`${meta.filePath}|${meta.mtimeMs}|${meta.size}`)
    .digest('hex')
    .slice(0, 16);
  const outPath = path.join(CACHE_DIR, `${hash}${targetExt}`);

  if (fs.existsSync(outPath)) {
    const outStat = await fsp.stat(outPath);
    if (outStat.size > 0) {
      return { convertedPath: outPath, renderExt: targetExt };
    }
  }

  if (process.platform === 'win32') {
    const psScript =
      meta.ext === '.doc'
        ? `
$ErrorActionPreference = 'Stop'
$src = $env:OV_SRC
$dst = $env:OV_DST
$app = $null
foreach ($progId in @('KWPS.Application', 'Word.Application')) {
  try { $app = New-Object -ComObject $progId; break } catch {}
}
if (-not $app) { throw 'NO_OFFICE_COM' }
try {
  $app.Visible = $false
  $app.DisplayAlerts = 0
  $doc = $app.Documents.Open($src, $false, $true)
  try { $doc.SaveAs2($dst, 16) } catch { $doc.SaveAs($dst, 16) }
  $doc.Close($false)
} finally {
  if ($app) { try { $app.Quit() } catch {} }
}
`
        : `
$ErrorActionPreference = 'Stop'
$src = $env:OV_SRC
$dst = $env:OV_DST
$app = $null
foreach ($progId in @('KWPP.Application', 'PowerPoint.Application')) {
  try { $app = New-Object -ComObject $progId; break } catch {}
}
if (-not $app) { throw 'NO_OFFICE_COM' }
try {
  $pres = $app.Presentations.Open($src, -1, 0, 0)
  $pres.SaveAs($dst, 24)
  $pres.Close()
} finally {
  if ($app) { try { $app.Quit() } catch {} }
}
`;
    try {
      await execFileAsync(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-Command', psScript],
        {
          timeout: 30000,
          env: { ...process.env, OV_SRC: meta.filePath, OV_DST: outPath },
        }
      );
      if (fs.existsSync(outPath) && (await fsp.stat(outPath)).size > 0) {
        return { convertedPath: outPath, renderExt: targetExt };
      }
    } catch {
      // Fall through to soffice
    }
  }

  try {
    const fmt = meta.ext === '.doc' ? 'docx' : 'pptx';
    await execFileAsync(
      'soffice',
      ['--headless', '--convert-to', fmt, '--outdir', CACHE_DIR, meta.filePath],
      { timeout: 30000 }
    );
    const loOut = path.join(
      CACHE_DIR,
      `${path.basename(meta.filePath, meta.ext)}${targetExt}`
    );
    if (fs.existsSync(loOut)) {
      await fsp.rename(loOut, outPath).catch(() => {});
      const finalPath = fs.existsSync(outPath) ? outPath : loOut;
      return { convertedPath: finalPath, renderExt: targetExt };
    }
  } catch {
    // Ignore
  }

  throw new Error(
    `旧版二进制格式 (${meta.ext}) 转换失败。请用 Word/WPS 将其另存为 ${targetExt} 后再预览。`
  );
}

async function listDirectory(dirPath) {
  const defaultDir = getQuickDirs()[0]?.path || os.homedir();
  const target =
    dirPath && dirPath.trim()
      ? path.resolve(dirPath.trim().replace(/^["']|["']$/g, ''))
      : defaultDir;

  const stat = await fsp.stat(target);
  if (!stat.isDirectory()) {
    throw new Error(`路径不是文件夹: ${target}`);
  }

  const dirents = await fsp.readdir(target, { withFileTypes: true });
  const folders = [];
  const files = [];

  for (const d of dirents) {
    if (
      d.name.startsWith('~$') ||
      d.name === 'System Volume Information' ||
      d.name === '$RECYCLE.BIN'
    ) {
      continue;
    }
    const full = path.join(target, d.name);
    if (d.isDirectory()) {
      folders.push({ name: d.name, path: full, isDir: true });
    } else if (d.isFile()) {
      const ext = path.extname(d.name).toLowerCase();
      const category = getCategory(ext);
      if (category) {
        try {
          const st = await fsp.stat(full);
          files.push({
            name: d.name,
            path: full,
            ext,
            category,
            size: st.size,
            modifiedAt: st.mtime.toISOString(),
            mtimeMs: Math.floor(st.mtimeMs),
            isDir: false,
          });
        } catch {
          // skip
        }
      }
    }
  }

  folders.sort((a, b) => a.name.localeCompare(b.name, 'zh-CN', { sensitivity: 'base' }));
  files.sort((a, b) => b.mtimeMs - a.mtimeMs);

  const parsed = path.parse(target);
  const parent = target !== parsed.root ? path.dirname(target) : null;

  return {
    directory: target,
    parent,
    folders: folders.slice(0, 300),
    files: files.slice(0, 300),
    totalFolders: folders.length,
    totalFiles: files.length,
  };
}

async function buildSiblingTabs(primaryFilePath, relatedFiles = []) {
  const map = new Map();
  const addItem = (meta) => {
    const key = path.normalize(meta.filePath || meta.path).toLowerCase();
    if (!map.has(key)) {
      map.set(key, {
        filePath: meta.filePath || meta.path,
        fileName: meta.fileName || meta.name,
        ext: meta.ext,
        category: meta.category,
        size: meta.size,
        mtimeMs: meta.mtimeMs || 0,
      });
    }
  };

  if (Array.isArray(relatedFiles)) {
    for (const rf of relatedFiles) {
      try {
        const m = await getFileMeta(rf);
        addItem(m);
      } catch {
        // skip
      }
    }
  }

  if (primaryFilePath) {
    try {
      const dir = path.dirname(primaryFilePath);
      const listing = await listDirectory(dir);
      for (const f of listing.files.slice(0, 40)) {
        addItem(f);
      }
    } catch {
      // ignore
    }
  }

  const list = Array.from(map.values());
  list.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return list.slice(0, 30);
}

function extractConvIdFromExtra(extra) {
  const meta = extra?._meta || extra?.requestInfo?._meta;
  if (!meta || typeof meta !== 'object') return '';
  for (const key of [
    'conversationId',
    'com.google.antigravity/conversationId',
    'antigravity/conversationId',
  ]) {
    if (typeof meta[key] === 'string' && UUID_RE.test(meta[key])) {
      return meta[key];
    }
  }
  return '';
}

async function readAppHtml() {
  const customPath = process.env.OFFICE_VIEWER_HTML;
  const htmlPath = customPath || path.join(PLUGIN_ROOT, 'dist', 'app.html');
  return fsp.readFile(htmlPath, 'utf-8');
}

function fileUriToLocalPath(uri) {
  if (!uri || typeof uri !== 'string') return '';
  if (!/^file:\/\//i.test(uri)) return '';
  try {
    // Normalize URL-encoded Windows drive colon (%3A) before fileURLToPath
    const normalized = uri.replace(/^file:\/\/\/([A-Za-z])%3A/i, 'file:///$1:');
    return fileURLToPath(normalized);
  } catch {
    try {
      let p = decodeURIComponent(uri.replace(/^file:\/\/(?:localhost)?\/?/i, ''));
      if (process.platform === 'win32') {
        p = p.replace(/\//g, '\\');
        if (/^\\[A-Za-z]:/.test(p)) p = p.slice(1);
      } else if (!p.startsWith('/')) {
        p = '/' + p;
      }
      return p;
    } catch {
      return '';
    }
  }
}

async function extractOfficeText(meta) {
  let readPath = meta.filePath;
  let renderExt = meta.ext;
  if (meta.ext === '.doc' || meta.ext === '.ppt') {
    const converted = await convertLegacyOffice(meta);
    readPath = converted.convertedPath;
    renderExt = converted.renderExt;
  }
  const buf = await fsp.readFile(readPath);

  if (meta.category === 'word') {
    const res = await mammoth.extractRawText({ buffer: buf });
    return {
      format: 'word',
      text: (res.value || '').trim(),
    };
  }

  if (meta.category === 'excel') {
    const wb =
      renderExt === '.csv' || renderExt === '.tsv'
        ? XLSX.read(decodeCsvText(buf), { type: 'string' })
        : XLSX.read(buf, { type: 'buffer', cellDates: true });
    const parts = [];
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      const csv = XLSX.utils.sheet_to_csv(sheet, { blankrows: false });
      parts.push(`## Sheet: ${name}\n${csv.trim()}`);
    }
    return {
      format: 'excel',
      sheets: wb.SheetNames,
      text: parts.join('\n\n'),
    };
  }

  if (meta.category === 'ppt') {
    const zip = await JSZip.loadAsync(buf);
    const slideFiles = Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
      .sort((a, b) => {
        const na = Number(a.match(/(\d+)\.xml$/)?.[1] || 0);
        const nb = Number(b.match(/(\d+)\.xml$/)?.[1] || 0);
        return na - nb;
      });
    const slides = [];
    for (let i = 0; i < slideFiles.length; i++) {
      const xml = await zip.files[slideFiles[i]].async('string');
      const texts = [...xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)].map((m) =>
        m[1]
          .replace(/&amp;/g, '&')
          .replace(/&lt;/g, '<')
          .replace(/&gt;/g, '>')
          .replace(/&quot;/g, '"')
      );
      let notes = '';
      const noteKey = `ppt/notesSlides/notesSlide${i + 1}.xml`;
      if (zip.files[noteKey]) {
        const nXml = await zip.files[noteKey].async('string');
        notes = [...nXml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)]
          .map((m) => m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>'))
          .join(' ')
          .trim();
      }
      slides.push(
        `## Slide ${i + 1}\n${texts.join(' ').trim()}${notes ? `\n[Notes]: ${notes}` : ''}`
      );
    }
    return {
      format: 'ppt',
      slideCount: slides.length,
      text: slides.join('\n\n'),
    };
  }

  throw new Error(`Unsupported category: ${meta.category}`);
}

const server = new McpServer({
  name: 'office-viewer',
  version: '2.0.0',
});

// 0. Native File-Tab Entrypoint — clicking ANY Office file link in chat or workspace opens this directly!
registerAppTool(
  server,
  'view_office_file',
  {
    title: 'Office Viewer',
    description:
      'Native Antigravity custom file viewer for Word (.docx/.doc), Excel (.xlsx/.xls/.xlsm/.csv/.tsv/.ods), and PowerPoint (.pptx/.ppt) files.',
    inputSchema: z.object({
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
    }),
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          {
            type: 'file',
            title: 'Office Viewer',
            extensions: SUPPORTED_EXTENSIONS,
          },
        ],
      },
    },
  },
  async ({ file } = {}) => {
    const name = file?.name || '';
    const resourceUri = file?.resourceUri || '';
    const localPath = fileUriToLocalPath(resourceUri);
    const hasLocal = Boolean(localPath && fs.existsSync(localPath));
    let meta = null;
    let siblings = [];
    let recent = [];
    if (hasLocal) {
      try {
        meta = await getFileMeta(localPath);
        recent = await recordRecent(meta);
        siblings = await buildSiblingTabs(meta.filePath);
      } catch {
        // fallback to host readServerResource
      }
    }
    return {
      content: [
        {
          type: 'text',
          text: name ? `Opened ${name} in Office Viewer.` : 'Opened Office Viewer.',
        },
      ],
      structuredContent: {
        mode: 'file_entrypoint',
        fileEntry: file || null,
        localPath: meta?.filePath || '',
        file: meta,
        directory: meta ? path.dirname(meta.filePath) : '',
        siblings,
        recent,
      },
    };
  }
);

// 1. Main UI tool (side pane "+" menu, left sidebar, & agent auto-preview)
registerAppTool(
  server,
  'open_office_file',
  {
    title: 'Office Viewer',
    description:
      'Open or update the Office Viewer side pane to automatically preview a Word (.docx/.doc), Excel (.xlsx/.xls/.csv), or PowerPoint (.pptx/.ppt) file, or browse Office documents for the current conversation.',
    inputSchema: z.object({
      filePath: z
        .string()
        .optional()
        .describe('Absolute path to the primary/newest local Word, Excel, or PowerPoint file to preview.'),
      relatedFiles: z
        .array(z.string())
        .optional()
        .describe('Optional list of other generated or companion Office file paths to include in the quick-switch bar.'),
      directory: z
        .string()
        .optional()
        .describe('Optional directory path to open in the Office Viewer file browser.'),
      conversationId: z
        .string()
        .optional()
        .describe('Current Antigravity conversation ID so the viewer scopes its document list and default directory to this conversation.'),
      workspaceDir: z
        .string()
        .optional()
        .describe('Current project workspace root directory (if the conversation belongs to a project).'),
    }),
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: 'Office Viewer' },
          { type: 'global', title: 'Office Viewer' },
        ],
      },
    },
  },
  async (args = {}, extra) => {
    const convId = args?.conversationId || extractConvIdFromExtra(extra);
    const convCtx = await getConversationContext(convId, args?.workspaceDir || '');
    const quickDirs = getQuickDirs(convCtx);

    if (args?.filePath && args.filePath.trim()) {
      try {
        const meta = await getFileMeta(args.filePath);
        const recent = await recordRecent(meta);
        const dir = path.dirname(meta.filePath);
        const siblings = await buildSiblingTabs(meta.filePath, [
          meta.filePath,
          ...(args.relatedFiles || []),
        ]);
        // Ensure the just-opened file appears at top of conversation docs immediately
        const convDocs = [
          {
            ...meta,
            lastStep: Number.MAX_SAFE_INTEGER,
            lastSeenAt: new Date().toISOString(),
            lastSeenMs: Date.now(),
          },
          ...convCtx.docs.filter(
            (d) => d.filePath.toLowerCase() !== meta.filePath.toLowerCase()
          ),
        ];
        return {
          content: [
            {
              type: 'text',
              text: `Opened ${meta.fileName} (${meta.category.toUpperCase()}, ${(meta.size / 1024).toFixed(1)} KB) in Office Viewer side pane.`,
            },
          ],
          structuredContent: {
            mode: 'file',
            file: meta,
            directory: dir,
            siblings,
            conversation: convCtx.conversation,
            conversations: convCtx.conversations,
            conversationDocs: convDocs,
            transcriptMtimeMs: convCtx.transcriptMtimeMs,
            quickDirs,
            recent,
          },
        };
      } catch (err) {
        const recent = await readRecent();
        return {
          isError: true,
          content: [{ type: 'text', text: `无法打开文件: ${err.message}` }],
          structuredContent: {
            mode: 'error',
            error: err.message,
            conversation: convCtx.conversation,
            conversations: convCtx.conversations,
            conversationDocs: convCtx.docs,
            transcriptMtimeMs: convCtx.transcriptMtimeMs,
            quickDirs,
            recent,
          },
        };
      }
    }

    const recent = await readRecent();
    const targetDir = args?.directory || convCtx.defaultDirectory;
    let dirListing = null;
    try {
      dirListing = await listDirectory(targetDir);
    } catch {
      dirListing = await listDirectory().catch(() => null);
    }

    return {
      content: [
        {
          type: 'text',
          text: `Office Viewer opened for conversation "${convCtx.conversation?.title || 'current'}" (${convCtx.docs.length} conversation docs, browsing ${dirListing?.directory || targetDir}).`,
        },
      ],
      structuredContent: {
        mode: 'browse',
        directory: dirListing?.directory || targetDir,
        listing: dirListing,
        conversation: convCtx.conversation,
        conversations: convCtx.conversations,
        conversationDocs: convCtx.docs,
        transcriptMtimeMs: convCtx.transcriptMtimeMs,
        quickDirs,
        recent,
      },
    };
  }
);

// 2. App-only tool: load binary file content + sibling tabs
registerAppTool(
  server,
  'app_load_file',
  {
    title: 'Load Office File Content',
    description: 'Reads an Office file from disk for rendering inside the Office Viewer UI.',
    inputSchema: z.object({
      filePath: z.string().describe('Absolute path to the file'),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath }) => {
    try {
      const meta = await getFileMeta(filePath);
      if (meta.size > MAX_FILE_BYTES) {
        return {
          isError: true,
          content: [
            {
              type: 'text',
              text: `文件过大 (${(meta.size / 1024 / 1024).toFixed(1)} MB)，超过侧边栏预览上限 (25 MB)。`,
            },
          ],
        };
      }

      let readPath = meta.filePath;
      let renderExt = meta.ext;
      let convertedFromLegacy = false;

      if (meta.ext === '.doc' || meta.ext === '.ppt') {
        const converted = await convertLegacyOffice(meta);
        readPath = converted.convertedPath;
        renderExt = converted.renderExt;
        convertedFromLegacy = true;
      }

      const buf = await fsp.readFile(readPath);
      const recent = await recordRecent(meta);
      const siblings = await buildSiblingTabs(meta.filePath);

      const payload = {
        filePath: meta.filePath,
        fileName: meta.fileName,
        ext: meta.ext,
        renderExt,
        category: meta.category,
        size: meta.size,
        modifiedAt: meta.modifiedAt,
        mtimeMs: meta.mtimeMs,
        directory: path.dirname(meta.filePath),
        convertedFromLegacy,
        siblings,
        recent,
      };

      if (renderExt === '.csv' || renderExt === '.tsv') {
        payload.csvText = decodeCsvText(buf);
      } else {
        payload.base64 = buf.toString('base64');
      }

      return {
        content: [{ type: 'text', text: `Loaded ${meta.fileName}` }],
        structuredContent: payload,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err.message }],
      };
    }
  }
);

// 3. App-only tool: load / switch conversation context (docs + default dir)
registerAppTool(
  server,
  'app_get_conversation',
  {
    title: 'Get Conversation Documents',
    description: 'Returns all Office documents from a conversation (newest first) and its default directory listing.',
    inputSchema: z.object({
      conversationId: z.string().optional(),
      workspaceDir: z.string().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ conversationId, workspaceDir } = {}) => {
    const convCtx = await getConversationContext(conversationId, workspaceDir || '');
    const quickDirs = getQuickDirs(convCtx);
    const recent = await readRecent();
    let listing = null;
    try {
      listing = await listDirectory(convCtx.defaultDirectory);
    } catch {
      listing = await listDirectory().catch(() => null);
    }
    return {
      content: [{ type: 'text', text: 'Conversation context loaded' }],
      structuredContent: {
        conversation: convCtx.conversation,
        conversations: convCtx.conversations,
        conversationDocs: convCtx.docs,
        transcriptMtimeMs: convCtx.transcriptMtimeMs,
        directory: listing?.directory || convCtx.defaultDirectory,
        listing,
        quickDirs,
        recent,
      },
    };
  }
);

// 4. App-only tool: lightweight poll for live file edits, new files, & conversation transcript updates
registerAppTool(
  server,
  'app_poll_updates',
  {
    title: 'Poll Directory, File & Conversation Updates',
    description: 'Checks if the current file was modified, a newer Office file appeared in the watched directory, or the conversation transcript updated.',
    inputSchema: z.object({
      filePath: z.string().optional(),
      directory: z.string().optional(),
      conversationId: z.string().optional(),
      knownMtimeMs: z.number().optional(),
      knownLatestMtimeMs: z.number().optional(),
      knownTranscriptMtimeMs: z.number().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({
    filePath,
    directory,
    conversationId,
    knownMtimeMs = 0,
    knownLatestMtimeMs = 0,
    knownTranscriptMtimeMs = 0,
  } = {}) => {
    try {
      let fileModified = false;
      let currentMtimeMs = knownMtimeMs;

      if (filePath && fs.existsSync(filePath)) {
        const st = await fsp.stat(filePath);
        currentMtimeMs = Math.floor(st.mtimeMs);
        if (knownMtimeMs > 0 && currentMtimeMs > knownMtimeMs) {
          fileModified = true;
        }
      }

      const watchDir = directory || (filePath ? path.dirname(filePath) : '');
      let siblings = [];
      let newestFile = null;

      if (watchDir && fs.existsSync(watchDir)) {
        siblings = await buildSiblingTabs(filePath || path.join(watchDir, '_'));
        if (siblings.length > 0) {
          const top = siblings[0];
          const sameAsCurrent =
            filePath &&
            path.normalize(top.filePath).toLowerCase() ===
              path.normalize(filePath).toLowerCase();
          if (
            !sameAsCurrent &&
            knownLatestMtimeMs > 0 &&
            top.mtimeMs > knownLatestMtimeMs
          ) {
            newestFile = top;
          }
        }
      }

      // Check if current conversation's transcript has updated
      let conversationDocs = null;
      let transcriptMtimeMs = knownTranscriptMtimeMs;
      if (conversationId && UUID_RE.test(conversationId)) {
        const tPath = path.join(
          BRAIN_ROOT,
          conversationId,
          '.system_generated',
          'logs',
          'transcript.jsonl'
        );
        if (fs.existsSync(tPath)) {
          const tStat = await fsp.stat(tPath);
          const curTMtime = Math.floor(tStat.mtimeMs);
          if (curTMtime > knownTranscriptMtimeMs) {
            const convCtx = await getConversationContext(conversationId);
            conversationDocs = convCtx.docs;
            transcriptMtimeMs = convCtx.transcriptMtimeMs;
          }
        }
      }

      return {
        content: [{ type: 'text', text: 'ok' }],
        structuredContent: {
          fileModified,
          currentMtimeMs,
          newestFile,
          latestMtimeMs: siblings[0]?.mtimeMs || knownLatestMtimeMs,
          siblings,
          conversationDocs,
          transcriptMtimeMs,
        },
      };
    } catch {
      return {
        content: [{ type: 'text', text: 'ok' }],
        structuredContent: { fileModified: false },
      };
    }
  }
);

// 5. App-only tool: list directory
registerAppTool(
  server,
  'app_list_dir',
  {
    title: 'List Office Directory',
    description: 'Lists folders and supported Office files inside a directory.',
    inputSchema: z.object({
      dirPath: z.string().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ dirPath } = {}) => {
    try {
      const listing = await listDirectory(dirPath);
      return {
        content: [{ type: 'text', text: `Listed ${listing.directory}` }],
        structuredContent: listing,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err.message }],
      };
    }
  }
);

// 6. App-only tool: home data
registerAppTool(
  server,
  'app_get_home',
  {
    title: 'Get Home Data',
    description: 'Returns quick-access directories and recently viewed Office files.',
    inputSchema: z.object({}),
    _meta: { ui: { visibility: ['app'] } },
  },
  async () => {
    const convCtx = await getConversationContext();
    const quickDirs = getQuickDirs(convCtx);
    const recent = await readRecent();
    return {
      content: [{ type: 'text', text: 'Home loaded' }],
      structuredContent: {
        conversation: convCtx.conversation,
        conversations: convCtx.conversations,
        conversationDocs: convCtx.docs,
        transcriptMtimeMs: convCtx.transcriptMtimeMs,
        defaultDirectory: convCtx.defaultDirectory,
        quickDirs,
        recent,
      },
    };
  }
);

// 7. App-only tool: open file in external default OS app (WPS / MS Office)
registerAppTool(
  server,
  'app_open_external',
  {
    title: 'Open File Externally',
    description: 'Opens a local Office file in the system default application (e.g. WPS / MS Office).',
    inputSchema: z.object({
      filePath: z.string(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath }) => {
    try {
      const meta = await getFileMeta(filePath);
      if (process.platform === 'win32') {
        spawn('cmd.exe', ['/c', 'start', '', meta.filePath], {
          detached: true,
          stdio: 'ignore',
          windowsHide: true,
        }).unref();
      } else if (process.platform === 'darwin') {
        spawn('open', [meta.filePath], { detached: true, stdio: 'ignore' }).unref();
      } else {
        spawn('xdg-open', [meta.filePath], { detached: true, stdio: 'ignore' }).unref();
      }
      return {
        content: [{ type: 'text', text: `Opened ${meta.fileName} externally` }],
        structuredContent: { ok: true },
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 8. App-only tool: reveal file in OS file manager (Windows Explorer / Finder)
registerAppTool(
  server,
  'app_reveal_in_explorer',
  {
    title: 'Reveal File in Explorer',
    description: 'Opens the OS file explorer and highlights the specified file.',
    inputSchema: z.object({
      filePath: z.string(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath }) => {
    try {
      const meta = await getFileMeta(filePath);
      if (process.platform === 'win32') {
        spawn('explorer.exe', [`/select,${meta.filePath}`], {
          detached: true,
          stdio: 'ignore',
        }).unref();
      } else if (process.platform === 'darwin') {
        spawn('open', ['-R', meta.filePath], { detached: true, stdio: 'ignore' }).unref();
      } else {
        spawn('xdg-open', [path.dirname(meta.filePath)], {
          detached: true,
          stdio: 'ignore',
        }).unref();
      }
      return {
        content: [{ type: 'text', text: `Revealed ${meta.fileName}` }],
        structuredContent: { ok: true },
      };
    } catch (err) {
      return { isError: true, content: [{ type: 'text', text: err.message }] };
    }
  }
);

// 9. Model tool: read structured text from Word, Excel, CSV/TSV/ODS, and PowerPoint
server.registerTool(
  'read_office_text',
  {
    title: 'Read Office Document Text',
    description:
      'Extracts readable text, spreadsheet sheets (CSV), or PowerPoint slide text + speaker notes from local Word (.docx/.doc), Excel (.xlsx/.xls/.xlsm/.csv/.tsv/.ods), and PowerPoint (.pptx/.ppt) files.',
    inputSchema: z.object({
      filePath: z.string().describe('Absolute path to the local Office document.'),
      maxChars: z
        .number()
        .int()
        .positive()
        .optional()
        .describe('Optional maximum character limit for the returned text (default 60000).'),
    }),
  },
  async ({ filePath, maxChars = 60000 }) => {
    try {
      const meta = await getFileMeta(filePath);
      const extracted = await extractOfficeText(meta);
      const truncated = extracted.text.length > maxChars;
      const body = truncated
        ? `${extracted.text.slice(0, maxChars)}\n\n...[truncated at ${maxChars} chars, total ${extracted.text.length}]`
        : extracted.text;
      return {
        content: [{ type: 'text', text: body || '(Document is empty)' }],
        structuredContent: {
          fileName: meta.fileName,
          filePath: meta.filePath,
          format: extracted.format,
          sheets: extracted.sheets,
          slideCount: extracted.slideCount,
          truncated,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: `读取文档失败: ${err.message}` }],
      };
    }
  }
);

// 10. App-only tool: locate a local file by filename when host resource proxy hits 10 MiB cap
registerAppTool(
  server,
  'app_locate_file',
  {
    title: 'Locate Local Office File',
    description: 'Searches conversation documents, recent files, and common/project directories for an Office file matching fileName.',
    inputSchema: z.object({
      fileName: z.string(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ fileName }) => {
    const target = path.basename(fileName || '').toLowerCase();
    if (!target) return { content: [{ type: 'text', text: 'not found' }], structuredContent: { filePath: '' } };

    // 1. Check recent files
    const recent = await readRecent();
    for (const item of recent) {
      if (item.fileName?.toLowerCase() === target && fs.existsSync(item.filePath)) {
        return { content: [{ type: 'text', text: item.filePath }], structuredContent: { filePath: item.filePath } };
      }
    }

    // 2. Check recent conversations' docs & project roots
    const convs = await getConversationList();
    for (const c of convs.slice(0, 6)) {
      const ctx = await getConversationContext(c.id);
      for (const d of ctx.docs) {
        if (d.fileName?.toLowerCase() === target && fs.existsSync(d.filePath)) {
          return { content: [{ type: 'text', text: d.filePath }], structuredContent: { filePath: d.filePath } };
        }
      }
      if (ctx.projectRoot && fs.existsSync(ctx.projectRoot)) {
        const direct = path.join(ctx.projectRoot, fileName);
        if (fs.existsSync(direct)) {
          return { content: [{ type: 'text', text: direct }], structuredContent: { filePath: direct } };
        }
      }
    }

    // 3. Check quick dirs (Desktop / Documents / Downloads) shallowly
    for (const qd of getQuickDirs().slice(0, 4)) {
      const direct = path.join(qd.path, fileName);
      if (fs.existsSync(direct)) {
        return { content: [{ type: 'text', text: direct }], structuredContent: { filePath: direct } };
      }
    }

    return { content: [{ type: 'text', text: 'not found' }], structuredContent: { filePath: '' } };
  }
);

// 11. App-only tool: remove recent
registerAppTool(
  server,
  'app_remove_recent',
  {
    title: 'Remove Recent File',
    description: 'Removes a file (or all files if omitted) from the recent files list.',
    inputSchema: z.object({
      filePath: z.string().optional(),
    }),
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ filePath } = {}) => {
    const recent = await removeRecent(filePath);
    return {
      content: [{ type: 'text', text: 'Updated recent list' }],
      structuredContent: { recent },
    };
  }
);

// 8. UI Resource
registerAppResource(
  server,
  'Office Viewer UI',
  APP_URI,
  {
    description: 'Interactive Word, Excel, and PowerPoint viewer for the Antigravity side pane.',
    mimeType: RESOURCE_MIME_TYPE,
    _meta: { ui: { prefersBorder: false } },
  },
  async () => {
    const html = await readAppHtml();
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: { ui: { prefersBorder: false } },
        },
      ],
    };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);
