

import { Capacitor } from '@capacitor/core'
import { useState, useRef, useEffect, useLayoutEffect, useCallback, Fragment } from 'react'
import { readKey, writeKey, saveState as storeSave } from './storage.js'
import pkg from '../package.json'
import * as mammoth from 'mammoth'
import { isNative, printHtml, savePdf, shareFile, shareText } from './native.js'
import { htmlToPdf, blobToBase64 } from './pdf.js'
import { paginateDom, restoreCaret } from './paginate.js'
import Splash from './Splash.jsx'
import cloudBg from './assets/cloud-bunny.jpg'
import cloudBgSoft from './assets/cloud-bunny-soft.jpg'
import {
  FileText, File, Smile, Cat as CatIcon, Star, Trash2, Folder as FolderIcon,
  FileDown, LayoutGrid, Search as SearchIcon, MoreVertical,
  FilePlus, Lock as LockIcon, RotateCcw, CheckSquare,
  Save, Undo2, Redo2, Clipboard, Scissors, Copy,
  Bold, Italic, Underline, Strikethrough, Subscript, Superscript,
  CaseSensitive, Eraser, Highlighter, Baseline,
  List, ListOrdered, IndentIncrease, IndentDecrease,
  AlignLeft, AlignCenter, AlignRight, AlignJustify,
  Minus, Plus, Image as ImageIcon, Calendar, Upload, Download, Printer,
  ArrowLeft, ArrowLeftRight, MousePointer2, FilePlus2,
  ZoomIn, ZoomOut, BookOpen, PenLine, Hash, PanelLeftClose, PanelLeft,
  Square, Type, RectangleVertical, RectangleHorizontal, SpellCheck, MessageSquarePlus,
  Table, Link2, ListTree, StickyNote, Users, Send, Keyboard, Info,
  ChevronDown, ChevronUp, ChevronLeft, ChevronRight, Pencil, X, Check,
  FolderInput, Share2, CircleCheck, Circle, CircleDot,
  ArrowDown, ArrowUp, Sun, Moon, NotebookPen, Shirt, Settings,
  Smartphone, Rabbit, Palette,
} from 'lucide-react'

/* ============================================================
   Writing Space — a small local diary / notes app.

   Persistence: uses the artifact's window.storage API (personal,
   not shared) instead of localStorage, which isn't available in
   this environment.

   Word export: builds a real .docx with the "docx" package (docx-export.js).
   Word import uses "mammoth", which converts real Word files to HTML.
   ============================================================ */

const STORAGE_KEY = 'word-space-app-state'

// Layout switcher: 'auto' follows the window width, the other two are forced by the person.
const NARROW_QUERY = '(max-width: 720px)'
const isNarrowNow = () => typeof window !== 'undefined' && !!window.matchMedia && window.matchMedia(NARROW_QUERY).matches

// crypto.randomUUID only exists in secure contexts (not on file:// or some webviews)
const uid = () => (typeof crypto !== 'undefined' && crypto.randomUUID)
  ? crypto.randomUUID()
  : `id-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`

// Bump DATA_VERSION only when the saved format changes in a way old data needs converting for
// (add the conversion to the load step). Old notes are always read, never discarded.
const DATA_VERSION = 2
const APP_VERSION = pkg.version
const BACKUP_KEY = `${'word-space-app-state'}:backup`
const PRE_UPDATE_KEY = `${'word-space-app-state'}:pre-update`
const CORRUPT_KEY = `${'word-space-app-state'}:unreadable`

const rangeOf = (m) => { const r = document.createRange(); r.setStart(m.node, m.start); r.setEnd(m.node, m.end); return r }
const clearFindHighlights = () => {
  try { window.CSS?.highlights?.delete('ws-find'); window.CSS?.highlights?.delete('ws-find-current') } catch { /* unsupported */ }
}
const nowMs = () => Date.now() // event-time clock; keeps the purity lint from mistaking handlers for render code
const escapeRegExp = (t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

// every place the search text appears in the given page elements
const collectMatches = (roots, findText, findCase) => {
  if (!findText) return []
  const re = new RegExp(escapeRegExp(findText), findCase ? 'g' : 'gi')
  const out = []
  roots.forEach((root) => {
    if (!root) return
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    let node
    while ((node = walker.nextNode())) {
      re.lastIndex = 0
      let m
      while ((m = re.exec(node.nodeValue))) {
        out.push({ node, start: m.index, end: m.index + m[0].length })
        if (m[0].length === 0) re.lastIndex++
      }
    }
  })
  return out
}

// Clipboard HTML from another site: keep the formatting, drop anything that could run code
const sanitizeHtml = (html) => {
  const doc = new DOMParser().parseFromString(html, 'text/html')
  doc.querySelectorAll('script,style,iframe,frame,object,embed,link,meta,base,form,input,button,textarea,select').forEach(n => n.remove())
  doc.body.querySelectorAll('*').forEach(el => {
    for (const attr of [...el.attributes]) {
      const name = attr.name.toLowerCase()
      // browsers ignore whitespace/control characters inside a scheme ("java\nscript:"), so strip them before checking
      const val = Array.from(attr.value).filter(ch => ch.charCodeAt(0) > 32).join('').toLowerCase()
      const isUrlAttr = name === 'href' || name === 'src' || name === 'xlink:href' || name === 'formaction'
      const unsafeUrl = isUrlAttr && (val.startsWith('javascript:') || val.startsWith('vbscript:') || (name !== 'src' && val.startsWith('data:text/html')))
      if (name.startsWith('on') || name === 'srcdoc' || unsafeUrl) el.removeAttribute(attr.name)
    }
  })
  return doc.body.innerHTML
}

// Shrink big photos so notes stay small and fast to save
const downscaleImage = (file, maxSide = 1400) => new Promise((resolve, reject) => {
  const url = URL.createObjectURL(file)
  const img = new Image()
  img.onload = () => {
    URL.revokeObjectURL(url)
    const ratio = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight))
    const w = Math.max(1, Math.round(img.naturalWidth * ratio))
    const h = Math.max(1, Math.round(img.naturalHeight * ratio))
    const canvas = document.createElement('canvas')
    canvas.width = w; canvas.height = h
    const ctx = canvas.getContext('2d')
    const keepAlpha = file.type === 'image/png' || file.type === 'image/gif' || file.type === 'image/webp'
    if (!keepAlpha) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h) }
    ctx.drawImage(img, 0, 0, w, h)
    resolve(keepAlpha ? canvas.toDataURL('image/png') : canvas.toDataURL('image/jpeg', 0.85))
  }
  img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('bad image')) }
  img.src = url
})

const parseSaved = (raw) => {
  const parsed = JSON.parse(raw)
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) throw new Error('unexpected data')
  return parsed
}
const buildSnapshot = (snap, files = snap.files) => JSON.stringify({
  dataVersion: DATA_VERSION,
  appVersion: APP_VERSION,
  files,
  folders: snap.folders,
  theme: snap.theme,
  sidebarCollapsed: snap.sidebarCollapsed,
  foldersExpanded: snap.foldersExpanded,
  viewPref: snap.viewPref,
})

function makePage(content = '') {
  return { id: uid(), content }
}

function pagesOf(file) {
  if (!file) return [makePage()]
  if (Array.isArray(file.pages) && file.pages.length) return file.pages
  return [makePage(file.content || '')]
}

function allHtml(file) {
  return pagesOf(file).map(p => p.content || '').join('')
}

function normalizeFile(file) {
  const pages = pagesOf(file)
  return {
    ...file,
    pages,
    content: pages.map(p => p.content || '').join(''),
    locked: !!file.locked,
    photo: file.photo || 'girl',
    accentColor: file.accentColor || null,
    pageBorder: file.pageBorder || 'none',
    watermark: file.watermark || '',
    margins: file.margins || 'normal',
    orientation: file.orientation || 'portrait',
    columns: file.columns || 1,
    lineSpacing: file.lineSpacing || 1.8,
  }
}

// Opening or viewing a note must not change its "modified" date. Browsers re-serialise HTML a little
// differently from what we stored, so compare the parsed form before deciding that something was edited.
const normHtml = (html) => { const d = document.createElement('div'); d.innerHTML = html || ''; return d.innerHTML }
const pagesDiffer = (before, after) => {
  if (before.length !== after.length) return true
  return after.some((p, i) => {
    const old = before[i]?.content ?? ''
    return p.content !== old && normHtml(p.content) !== normHtml(old)
  })
}

const THEMES = ['light', 'dark', 'diary', 'plaid', 'cloud']
const THEME_META = {
  light: { Icon: Sun, label: 'Light mode' },
  dark: { Icon: Moon, label: 'Dark mode' },
  diary: { Icon: NotebookPen, label: 'Diary mode' },
  plaid: { Icon: Shirt, label: 'Plaid mode' },
  cloud: { Icon: Rabbit, label: 'Bunny mode' },
}

function ThemeIcon({ theme, size = 16 }) {
  const Icon = THEME_META[theme].Icon
  return <Icon size={size} aria-hidden="true" />
}
// what each theme looks like, for the theme picker's mini previews
const THEME_PREVIEW = {
  light: { name: 'Light', note: 'Clean white pages', bg: '#e9edf5', paper: '#ffffff', ink: '#cbd2de', accent: '#646cff' },
  dark: { name: 'Dark', note: 'Easy on the eyes at night', bg: '#0a1020', paper: '#141c31', ink: '#3a4566', accent: '#7c83ff' },
  diary: { name: 'Diary', note: 'Handwriting and warm paper', bg: '#55423f', paper: '#fdf3e7', ink: '#d9c3ad', accent: '#c07a5a' },
  plaid: { name: 'Plaid', note: 'Cosy checked fabric', bg: 'repeating-linear-gradient(0deg, #3a2414 0 6px, #1b120a 6px 12px), #1b120a', paper: '#f6ead7', ink: '#d6c2a4', accent: '#c2410c' },
  cloud: { name: 'Bunny', note: 'Sky and clouds wallpaper', bg: 'linear-gradient(180deg, #9fd0ee, #5695c1)', paper: '#ffffff', ink: '#c8dcef', accent: '#3b82f6' },
}
const NEXT_THEME = { light: 'dark', dark: 'diary', diary: 'plaid', plaid: 'cloud', cloud: 'light' }
const THEME_BG = { light: '#ffffff', dark: '#0a1020', diary: '#55423f', plaid: '#1b120a', cloud: '#5695c1' }

const PHOTO_OPTIONS = [
  { id: 'girl', label: 'Sketch girl', src: 'data:image/jpeg;base64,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' },
  { id: 'bunny_mauve', label: 'Bunny charm (mauve)', src: 'data:image/jpeg;base64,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' },
  { id: 'bunny_pink', label: 'Bunny charm (pink)', src: 'data:image/jpeg;base64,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' },
]

const FOLDER_PALETTE = [
  'var(--folder-1)', 'var(--folder-2)', 'var(--folder-3)', 'var(--folder-4)',
  'var(--folder-5)', 'var(--folder-6)', 'var(--folder-7)', 'var(--folder-8)',
]
function colorForIndex(i) { return FOLDER_PALETTE[i % FOLDER_PALETTE.length] }
// colours a folder can be given by hand; without one it keeps the theme colour for its place in the list
const FOLDER_COLOR_CHOICES = [
  { value: '#ef4444', label: 'Red' }, { value: '#f97316', label: 'Orange' }, { value: '#f59e0b', label: 'Amber' },
  { value: '#22c55e', label: 'Green' }, { value: '#14b8a6', label: 'Teal' }, { value: '#38bdf8', label: 'Sky' },
  { value: '#3b82f6', label: 'Blue' }, { value: '#6366f1', label: 'Indigo' }, { value: '#a855f7', label: 'Purple' },
  { value: '#ec4899', label: 'Pink' }, { value: '#a1785c', label: 'Brown' }, { value: '#94a3b8', label: 'Grey' },
]
const isThemeFolderColor = (color) => !color || FOLDER_PALETTE.includes(color)
// a hand-picked colour, or the theme colour for that place in the list when none is given
function withFolderColor(folders, id, color) {
  return folders.map((f, i) => (f.id === id ? { ...f, color: color || colorForIndex(i) } : f))
}

const DEFAULT_FOLDERS = [
  { id: 'my-writing', name: 'My writing' },
  { id: 'important-info', name: 'Important info' },
  { id: 'uni', name: 'Uni' },
  { id: 'chaotic-ordered', name: 'Chaotic ordered' },
  { id: 'travel-with-rayan', name: 'Travel with rayan' },
  { id: 'daily', name: 'Daily' },
  { id: 'home-management', name: 'Home management' },
  { id: 'action-memo', name: 'Action memo' },
].map((f, i) => ({ ...f, color: colorForIndex(i) }))

const DEFAULT_FOLDER = DEFAULT_FOLDERS[0].id

function makeFile({ name = 'Untitled', folder = DEFAULT_FOLDER, legacy = false } = {}) {
  return {
    id: uid(),
    name,
    content: '',
    pages: [makePage()],
    updatedAt: Date.now(),
    favorite: false,
    folder,
    trashed: false,
    trashedAt: null,
    legacy,
    locked: false,
    photo: PHOTO_OPTIONS[0].id,
    accentColor: null,
    pageBorder: 'none',
    watermark: '',
    margins: 'normal',
    orientation: 'portrait',
    columns: 1,
    lineSpacing: 1.8,
  }
}

function wordCount(html) {
  const text = html.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').trim()
  return text ? text.split(/\s+/).length : 0
}
function charCount(html) {
  return html.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').length
}
// list cards: an entry without its own title is shown by its first words, like Samsung Notes
const isDefaultName = (name) => !name || !name.trim() || /^untitled$/i.test(name.trim())
function cardTitleOf(f) {
  if (!isDefaultName(f.name)) return f.name
  const text = plainText(allHtml(f))
  if (!text) return 'Untitled'
  return text.length > 48 ? text.slice(0, 48).replace(/\s+\S*$/, '') + '\u2026' : text
}
function cardPreviewOf(f) {
  return isDefaultName(f.name) ? '' : plainText(allHtml(f)).slice(0, 120)
}
function snippetOf(html) {
  const text = html.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim()
  return text.slice(0, 90)
}

// ---- word search: looks through the whole entry (every page), ignores case and accents,
// and every word you type has to appear somewhere (in any order) ----
const foldText = (str) => str.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
function plainText(html) {
  return html
    .replace(/<(script|style)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<\/?(p|div|br|li|ul|ol|h[1-6]|tr|td|th|table|blockquote|pre|hr)\b[^>]*>/gi, ' ')
    .replace(/<[^>]*>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&amp;/g, '&')
    .replace(/\s+/g, ' ').trim()
}
const searchCache = new WeakMap() // file object -> its text, so typing doesn't re-read every entry
function searchIndex(f) {
  let e = searchCache.get(f)
  if (!e) {
    const body = plainText(allHtml(f))
    e = { body, foldedBody: foldText(body), foldedName: foldText(f.name || '') }
    searchCache.set(f, e)
  }
  return e
}
const searchTerms = (q) => foldText(q).split(/\s+/).filter(Boolean)
function fileMatches(f, terms) {
  const e = searchIndex(f)
  return terms.every(t => e.foldedName.includes(t) || e.foldedBody.includes(t))
}
// the bit of the entry around the first hit, so you can see why it matched
function excerptOf(f, terms) {
  const e = searchIndex(f)
  if (!terms.length || e.foldedBody.length !== e.body.length) return e.body.slice(0, 90)
  let at = -1
  for (const t of terms) {
    const i = e.foldedBody.indexOf(t)
    if (i !== -1 && (at === -1 || i < at)) at = i
  }
  if (at === -1 || at < 40) return e.body.slice(0, 90)
  let start = Math.max(0, at - 30)
  const sp = e.body.indexOf(' ', start)
  if (sp !== -1 && sp < at) start = sp + 1
  return '\u2026' + e.body.slice(start, start + 110)
}
const bodyHit = (f, terms) => terms.some(t => searchIndex(f).foldedBody.includes(t))
function highlightNodes(text, terms) {
  if (!terms.length) return text
  const folded = foldText(text)
  if (folded.length !== text.length) return text
  const marks = new Array(text.length).fill(false)
  for (const t of terms) {
    let i = folded.indexOf(t)
    while (i !== -1) {
      for (let k = i; k < i + t.length; k++) marks[k] = true
      i = folded.indexOf(t, i + t.length)
    }
  }
  const out = []
  let i = 0
  let key = 0
  while (i < text.length) {
    let j = i
    while (j < text.length && marks[j] === marks[i]) j++
    const seg = text.slice(i, j)
    out.push(marks[i] ? <mark key={key++} className="search-hit">{seg}</mark> : seg)
    i = j
  }
  return out
}

const NOTE_COLORS = ['#646cff', '#41d1ff', '#a78bfa', '#34d399', '#fb923c']
function colorForId(id) {
  let sum = 0
  for (let i = 0; i < id.length; i++) sum += id.charCodeAt(i)
  return NOTE_COLORS[sum % NOTE_COLORS.length]
}

const startOfDay = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate())
function dayDiff(ts) {
  return Math.round((startOfDay(new Date()) - startOfDay(new Date(ts))) / 86400000)
}

// Label shown on each entry: Today, Yesterday, a weekday for the past week, otherwise the date.
function formatDate(ts) {
  const d = new Date(ts)
  const diff = dayDiff(ts)
  if (diff <= 0) return 'Today'
  if (diff === 1) return 'Yesterday'
  if (diff < 7) return d.toLocaleDateString(undefined, { weekday: 'long' })
  const sameYear = d.getFullYear() === new Date().getFullYear()
  return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: sameYear ? undefined : 'numeric' })
}

// Section header the entry sits under when sorted by date: Today, Yesterday, Previous 7 days, This month, Last month, then months/years.
function dateGroupLabel(ts) {
  const d = new Date(ts)
  const now = new Date()
  const diff = dayDiff(ts)
  if (diff <= 0) return 'Today'
  if (diff === 1) return 'Yesterday'
  if (diff < 7) return 'Previous 7 days'
  const monthsAgo = (now.getFullYear() - d.getFullYear()) * 12 + (now.getMonth() - d.getMonth())
  if (monthsAgo <= 0) return 'Earlier this month'
  if (monthsAgo === 1) return 'Last month'
  if (d.getFullYear() === now.getFullYear()) return d.toLocaleDateString(undefined, { month: 'long' })
  return d.toLocaleDateString(undefined, { month: 'long', year: 'numeric' })
}

const FONTS = ['Georgia, serif', 'Calibri, sans-serif', 'Arial, sans-serif', '"Times New Roman", serif', '"Courier New", monospace']
const SIZES = [
  { label: '10', value: '2' },
  { label: '12', value: '3' },
  { label: '14', value: '4' },
  { label: '18', value: '5' },
  { label: '24', value: '6' },
  { label: '32', value: '7' },
]

// Five working tabs (plus File). Draw, Design, References, Mailings and Help were folded into these.
const RIBBON_TABS = ['Home', 'Insert', 'Layout', 'Review', 'View']
const TEXT_COLORS = ['#111827', '#6b7280', '#dc2626', '#ea580c', '#ca8a04', '#16a34a', '#0d9488', '#2563eb', '#7c3aed', '#db2777']
const HIGHLIGHTS = ['#fff176', '#ffcc80', '#ff8a80', '#f48fb1', '#ce93d8', '#90caf9', '#80deea', '#a5d6a7']
const ACCENT_COLORS = ['#646cff', '#41d1ff', '#f97316', '#22c55e', '#ec4899', '#eab308', '#64748b']
const QUICK_SYMBOLS = ['©', '®', '™', '§', '¶', '†', '‡', '•', '…', '–', '—']
const MARGIN_OPTIONS = [
  { id: 'normal', label: 'Normal' },
  { id: 'narrow', label: 'Narrow' },
  { id: 'wide', label: 'Wide' },
]
const STYLE_PRESETS = [
  { id: 'normal', label: 'Normal', preview: 'AaBbCc', block: 'p' },
  { id: 'h1', label: 'Heading 1', preview: 'AaBb', block: 'h1' },
  { id: 'h2', label: 'Heading 2', preview: 'AaBbC', block: 'h2' },
  { id: 'h3', label: 'Heading 3', preview: 'AaBbCc', block: 'h3' },
]

// phone formatting sheet: four tasks instead of the six desktop ribbon tabs
const M_SHEET_TABS = [
  { id: 'Text', label: 'Text', Icon: Type },
  { id: 'Paragraph', label: 'Paragraph', Icon: AlignLeft },
  { id: 'Insert', label: 'Insert', Icon: Plus },
  { id: 'Page', label: 'Page', Icon: FileText },
]

const NAV = { ALL: 'all', OLD: 'old', FAVORITES: 'favorites', TRASH: 'trash' }

// Recently deleted: entries wait here this long before they're removed for good, like on phones
const KEEP_DELETED_DAYS = 30
const DAY_MS = 24 * 60 * 60 * 1000
function deletedDaysLeft(f) {
  const left = Math.ceil(((f.trashedAt ?? f.updatedAt ?? Date.now()) + KEEP_DELETED_DAYS * DAY_MS - Date.now()) / DAY_MS)
  return Math.max(1, Math.min(KEEP_DELETED_DAYS, left))
}
const daysLeftLabel = (f) => { const d = deletedDaysLeft(f); return d === 1 ? '1 day left' : `${d} days left` }

function navLabel(navFilter, folders) {
  if (navFilter === NAV.ALL) return 'All entries'
  if (navFilter === NAV.OLD) return 'Old entries'
  if (navFilter === NAV.FAVORITES) return 'Favorites'
  if (navFilter === NAV.TRASH) return 'Recently deleted'
  const folder = folders.find(f => f.id === navFilter)
  return folder ? folder.name : 'All entries'
}

function initialsOf(name) {
  return name.trim().slice(0, 2).toUpperCase() || 'GU'
}

function escapeHtml(str) {
  return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

// ---- Simple Word (.doc) export: only the fallback if building a real .docx fails (see docx-export.js) ----
function downloadAsWord(filename, title, bodyHtml) {
  const doc = `<!doctype html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="utf-8">
<title>${escapeHtml(title || 'Untitled')}</title>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom><w:DoNotOptimizeForBrowser/></w:WordDocument></xml><![endif]-->
<style>
  body { font-family: Calibri, Georgia, serif; font-size: 12pt; line-height: 1.5; color: #1f1f1f; }
  h1 { font-size: 22pt; margin-bottom: 18pt; }
  h2 { font-size: 17pt; }
  h3 { font-size: 13pt; }
</style>
</head>
<body>
<h1>${escapeHtml(title || 'Untitled')}</h1>
${bodyHtml && bodyHtml.trim() ? bodyHtml : '<p>&nbsp;</p>'}
</body>
</html>`
  if (isNative) return shareFile(`${filename || 'Untitled'}.doc`, '\ufeff' + doc)
  const blob = new Blob(['\ufeff', doc], { type: 'application/msword' })
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = `${filename || 'Untitled'}.doc`
  a.click()
  URL.revokeObjectURL(url)
}

// ---- Backspace at the edges of a page ----
// Every page is its own editable box and the title is its own input, so the browser's Backspace stops
// dead at a boundary. Treat the entry as one continuous document instead:
//   start of page 1  -> hop up into the title (like Notes apps)
//   start of page N  -> pull the page up into the previous one; an empty page simply disappears
const isBlankPage = (el) => !el.textContent.replace(/[\u200b\u00a0\s]/g, '') && !el.querySelector('img, hr, table, video, iframe')
function caretAtStartOf(root) {
  const sel = window.getSelection()
  if (!sel || !sel.rangeCount || !sel.isCollapsed || !root.contains(sel.anchorNode)) return false
  const probe = document.createRange()
  probe.selectNodeContents(root)
  probe.setEnd(sel.anchorNode, sel.anchorOffset)
  const before = probe.cloneContents()
  // text, an empty line (<br>), a list item or a picture before the caret all mean "not at the start"
  return !before.textContent.replace(/\u200b/g, '') && !before.querySelector('br, img, hr, table, li, video, iframe')
}
function pullPageUp(index, { pageRefs, stateRef, setFiles, setActivePageIndex, setSaveState }) {
  const el = pageRefs.current[index]
  const prev = pageRefs.current[index - 1]
  if (!el || !prev) return
  if (isBlankPage(prev)) prev.innerHTML = ''
  // note where the old text ends so the caret lands exactly on the join
  let end = prev
  while (end.lastChild) end = end.lastChild
  const caret = document.createRange()
  if (end.nodeType === 3) caret.setStart(end, end.length)
  else if (end.nodeName === 'BR') caret.setStartBefore(end)
  else caret.setStart(end, end.childNodes.length)
  caret.collapse(true)
  if (!isBlankPage(el)) prev.insertAdjacentHTML('beforeend', el.innerHTML)
  if (!prev.firstChild) prev.innerHTML = '<br>'
  const id = stateRef.current.activeId
  setFiles(files => files.map(f => {
    if (f.id !== id) return f
    const pages = pagesOf(f)
      .map((p, i) => ({ ...p, content: pageRefs.current[i]?.innerHTML ?? p.content ?? '' }))
      .filter((_, i) => i !== index)
    return { ...f, pages, content: pages.map(p => p.content).join(''), updatedAt: Date.now() }
  }))
  setActivePageIndex(index - 1)
  setSaveState('unsaved')
  prev.focus()
  const sel = window.getSelection()
  sel.removeAllRanges()
  sel.addRange(caret)
  prev.scrollIntoView({ block: 'nearest' })
}
// returns true when it took over the keypress
function backspaceAtPageEdge(e, ctx) {
  if (e.isComposing || e.defaultPrevented) return false
  const t = e.target
  const node = t && t.nodeType === 1 ? t : t?.parentElement
  const root = node?.closest?.('.canvas-input')
  if (!root || !root.isContentEditable || !caretAtStartOf(root)) return false
  const anchor = window.getSelection().anchorNode
  const host = anchor && anchor.nodeType === 1 ? anchor : anchor?.parentElement
  if (host?.closest('td, th')) return false // table cells keep the browser's behaviour
  const index = ctx.pageRefs.current.indexOf(root)
  if (index < 0) return false
  if (index === 0) {
    // the phone layout keeps the title in the top bar, so use whichever title box is on screen
    const title = [root.closest('.canvas-page')?.querySelector('.canvas-title'), root.closest('.app')?.querySelector('.m-word-title')].find(t => t?.offsetParent)
    if (!title || title.disabled) return false
    e.preventDefault()
    title.focus()
    title.setSelectionRange(title.value.length, title.value.length)
    return true
  }
  const prev = ctx.pageRefs.current[index - 1]
  if (!prev || !prev.isContentEditable) return false
  e.preventDefault()
  pullPageUp(index, ctx)
  return true
}

// A button that opens a small floating panel (colour palette, "more" list, export menu ...).
// The panel is positioned with `fixed`, so the ribbon's scrolling area can never clip it.
function RibbonMenu({ open, onToggle, trigger, title, triggerClass = 'ribbon-btn', align = 'left', disabled, children }) {
  const btnRef = useRef(null)
  const [pos, setPos] = useState(null)
  useLayoutEffect(() => {
    if (!open || !btnRef.current) { setPos(null); return }
    const r = btnRef.current.getBoundingClientRect()
    setPos({ top: r.bottom + 6, left: r.left, right: window.innerWidth - r.right })
  }, [open])
  let style = { visibility: 'hidden' }
  if (pos) style = align === 'right' ? { top: pos.top, right: Math.max(8, pos.right) } : { top: pos.top, left: Math.max(8, Math.min(pos.left, window.innerWidth - 268)) }
  return (
    <>
      <button ref={btnRef} type="button" className={triggerClass + (open ? ' open' : '')} onClick={onToggle} title={title} aria-label={title} aria-haspopup="menu" aria-expanded={!!open} disabled={disabled} data-ribbon-menu>{trigger}</button>
      <Presence show={!!open}>{open && (
        <div className="ribbon-pop" role="menu" style={style} onMouseDown={(e) => { if (e.target.closest('button')) e.preventDefault() }}>{children}</div>
      )}</Presence>
    </>
  )
}

/* ---- writing buddy: a little animated friend that lives in the editor ---- */
const BUDDY_SPRITE = 'data:image/webp;base64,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'
const BUDDY_FRAMES = 13
const BUDDY_FRAME_MS = 33
const BUDDY_SIZES = { small: 52, medium: 68, large: 92 }
const BUDDY_SIZE_NAMES = { small: 'Small', medium: 'Medium', large: 'Large' }
const BUDDY_KEY = 'ws-buddy'
function readBuddyPrefs() {
  try { return JSON.parse(localStorage.getItem(BUDDY_KEY) || '{}') || {} } catch { return {} }
}
function writeBuddyPrefs(patch) {
  try { localStorage.setItem(BUDDY_KEY, JSON.stringify({ ...readBuddyPrefs(), ...patch })) } catch { /* private mode: keep going */ }
}
function viewportSize() {
  const vv = typeof window !== 'undefined' ? window.visualViewport : null
  return { w: vv ? vv.width : window.innerWidth, h: vv ? vv.height : window.innerHeight }
}
function WritingBuddy({ onHide, size = BUDDY_SIZES.medium, reactToTyping = true }) {
  const BUDDY_SIZE = size
  const [frame, setFrame] = useState(0)
  const [hop, setHop] = useState(0)
  const [dragging, setDragging] = useState(false)
  const [hint, setHint] = useState(() => !readBuddyPrefs().seenHint)
  const [vp, setVp] = useState(viewportSize)
  const [pos, setPos] = useState(() => { const p = readBuddyPrefs(); return typeof p.x === 'number' && typeof p.y === 'number' ? { x: p.x, y: p.y } : null })
  const playRef = useRef({ timer: 0, left: 0 })
  const lastAutoRef = useRef(0)
  const gestureRef = useRef(null)
  const reducedMotion = typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches

  const play = useCallback((loops = 1) => {
    const st = playRef.current
    st.left = Math.max(st.left, loops * BUDDY_FRAMES)
    if (st.timer) return
    let f = 0
    st.timer = setInterval(() => {
      f = (f + 1) % BUDDY_FRAMES
      st.left -= 1
      setFrame(f)
      if (st.left <= 0) { clearInterval(st.timer); st.timer = 0; setFrame(0) }
    }, BUDDY_FRAME_MS)
  }, [])

  useEffect(() => () => clearInterval(playRef.current.timer), [])

  // keep it on screen when the keyboard opens or the phone rotates
  useEffect(() => {
    const onResize = () => setVp(viewportSize())
    window.addEventListener('resize', onResize)
    window.visualViewport?.addEventListener('resize', onResize)
    return () => { window.removeEventListener('resize', onResize); window.visualViewport?.removeEventListener('resize', onResize) }
  }, [])

  // a little head tilt now and then while you write
  useEffect(() => {
    if (reducedMotion || !reactToTyping) return
    const onInput = (e) => {
      if (!e.target?.closest?.('.canvas-input')) return
      const now = Date.now()
      if (now - lastAutoRef.current < 6000) return
      lastAutoRef.current = now
      play(1)
    }
    document.addEventListener('input', onInput, true)
    return () => document.removeEventListener('input', onInput, true)
  }, [play, reducedMotion, reactToTyping])

  // say hello the first time
  useEffect(() => {
    const t = setTimeout(() => play(2), 450)
    if (!hint) return () => clearTimeout(t)
    const h = setTimeout(() => { setHint(false); writeBuddyPrefs({ seenHint: true }) }, 4500)
    return () => { clearTimeout(t); clearTimeout(h) }
  }, []) // eslint-disable-line react-hooks/exhaustive-deps

  const margin = 6
  const maxX = Math.max(margin, vp.w - BUDDY_SIZE - margin)
  const maxY = Math.max(margin, vp.h - BUDDY_SIZE - margin)
  const left = pos ? Math.min(maxX, Math.max(margin, pos.x * vp.w)) : maxX - 8
  const top = pos ? Math.min(maxY, Math.max(margin, pos.y * vp.h)) : Math.max(margin, vp.h * 0.62)

  const endGesture = () => { const g = gestureRef.current; if (g) clearTimeout(g.press); gestureRef.current = null; setDragging(false) }
  const onPointerDown = (e) => {
    if (e.button && e.button !== 0) return
    try { e.currentTarget.setPointerCapture?.(e.pointerId) } catch { /* the pointer already ended */ }
    const g = { id: e.pointerId, sx: e.clientX, sy: e.clientY, ox: left, oy: top, moved: false, held: false }
    g.press = setTimeout(() => {
      g.held = true
      try { navigator.vibrate?.(12) } catch { /* not supported */ }
      onHide()
    }, 550)
    gestureRef.current = g
  }
  const onPointerMove = (e) => {
    const g = gestureRef.current
    if (!g || g.id !== e.pointerId || g.held) return
    const dx = e.clientX - g.sx, dy = e.clientY - g.sy
    if (!g.moved && Math.hypot(dx, dy) < 8) return
    if (!g.moved) { g.moved = true; clearTimeout(g.press); setDragging(true); if (hint) { setHint(false); writeBuddyPrefs({ seenHint: true }) } }
    const nx = Math.min(maxX, Math.max(margin, g.ox + dx)), ny = Math.min(maxY, Math.max(margin, g.oy + dy))
    setPos({ x: nx / vp.w, y: ny / vp.h })
  }
  const onPointerUp = (e) => {
    const g = gestureRef.current
    if (!g || g.id !== e.pointerId) return
    if (g.moved) writeBuddyPrefs({ x: (pos?.x ?? left / vp.w), y: (pos?.y ?? top / vp.h) })
    else if (!g.held) {
      play(2); setHop(h => h + 1)
      if (hint) { setHint(false); writeBuddyPrefs({ seenHint: true }) }
    }
    endGesture()
  }

  return (
    <div className={'wb' + (dragging ? ' is-dragging' : '')} style={{ left, top, width: BUDDY_SIZE, height: BUDDY_SIZE }}>
      {hint && <div className={'wb-hint' + (left > vp.w / 2 ? ' wb-hint-left' : '')} role="status">Tap me, drag me, or hold to hide</div>}
      <div
        key={hop}
        className={'wb-body' + (hop ? ' wb-hop' : '')}
        role="button"
        tabIndex={0}
        aria-label="Writing buddy. Tap to play, drag to move, press and hold to hide."
        title="Writing buddy"
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={endGesture}
        onContextMenu={(e) => e.preventDefault()}
        onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); play(2); setHop(h => h + 1) } }}
        style={{ backgroundImage: `url(${BUDDY_SPRITE})`, backgroundSize: `${BUDDY_SIZE * BUDDY_FRAMES}px ${BUDDY_SIZE}px`, backgroundPosition: `${-frame * BUDDY_SIZE}px 0` }}
      />
    </div>
  )
}

/* ---- home cat: a little cat that strolls along the bottom of the home screen ---- */
const CAT_SPRITE = 'data:image/webp;base64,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'
const CAT_SIZES = { small: 64, medium: 88, large: 116 } // cat height in px
const CAT_SIZE_NAMES = { small: 'Small', medium: 'Medium', large: 'Large' }
const catWidth = (h) => Math.round(h * 138 / 144)
const CAT_MOVES = {
  roam: { name: 'Explores', sub: 'Strolls around, hops up onto your entry cards and stops for naps', jump: 0.45, speed: 38, sitChance: 0.4, sitMin: 2000, sitRand: 3500, walkMin: 3000, walkRand: 4000 },
  lazy: { name: 'Lazy', sub: 'Mostly naps, with a slow stretch or a hop now and then', jump: 0.12, speed: 18, sitChance: 0.8, sitMin: 6000, sitRand: 8000, walkMin: 1500, walkRand: 2000 },
  still: { name: 'Stays put', sub: 'Sits in one spot until you move it', speed: 0 },
}
const CAT_PLACES = { all: 'Anywhere', left: 'Left', middle: 'Middle', right: 'Right' }
const CAT_STEP_S = 16 / 60 // the original animation swaps legs every 16 frames at 60fps
const CAT_KEY = 'ws-cat'
function readCatPrefs() {
  try { return JSON.parse(localStorage.getItem(CAT_KEY) || '{}') || {} } catch { return {} }
}
function writeCatPrefs(patch) {
  try { localStorage.setItem(CAT_KEY, JSON.stringify({ ...readCatPrefs(), ...patch })) } catch { /* private mode: keep going */ }
}
// How much of each screen edge the phone keeps for itself: the home indicator or gesture bar,
// the three-button nav bar, notches and rounded corners. env() covers iOS and newer Android
// WebViews; Capacitor's edge-to-edge mode also hands older Android WebViews --safe-area-inset-* values.
let catInsetProbe = null
function readSafeInsets() {
  if (typeof document === 'undefined' || !document.body) return { top: 0, right: 0, bottom: 0, left: 0 }
  if (!catInsetProbe || !catInsetProbe.isConnected) {
    catInsetProbe = document.createElement('div')
    catInsetProbe.setAttribute('aria-hidden', 'true')
    catInsetProbe.style.cssText = 'position:fixed;left:0;top:0;width:0;height:0;visibility:hidden;pointer-events:none;' +
      'padding:env(safe-area-inset-top,0px) env(safe-area-inset-right,0px) env(safe-area-inset-bottom,0px) env(safe-area-inset-left,0px)'
    document.body.appendChild(catInsetProbe)
  }
  const cs = getComputedStyle(catInsetProbe)
  const root = getComputedStyle(document.documentElement)
  const side = (name, pad) => Math.max(parseFloat(pad) || 0, parseFloat(root.getPropertyValue('--safe-area-inset-' + name)) || 0)
  return { top: side('top', cs.paddingTop), right: side('right', cs.paddingRight), bottom: side('bottom', cs.paddingBottom), left: side('left', cs.paddingLeft) }
}
const CAT_EDGE_GAP = 16 // the same gap the New entry button keeps above the bottom edge

function HomeCat({ onHide, size = CAT_SIZES.medium, movement = 'roam', place = 'all' }) {
  const CAT_H = size
  const CAT_W = catWidth(size)
  const opts = useRef({})
  opts.current = { h: CAT_H, w: CAT_W, move: CAT_MOVES[movement] ? movement : 'roam', place: CAT_PLACES[place] ? place : 'all' }
  const wrapRef = useRef(null)
  const bodyRef = useRef(null)
  const [hint, setHint] = useState(() => !readCatPrefs().seenHint)
  const hintRef = useRef(hint)
  const [hop, setHop] = useState(0)
  const [held, setHeld] = useState(false)
  const [fx, setFx] = useState([]) // floating hearts and the purr bubble
  const insets = useRef({ top: 0, right: 0, bottom: 0, left: 0 })
  const st = useRef({ x: null, y: null, surf: null, jump: null, ignore: null, dir: -1, mode: 'walk', until: 0, frame: 0, acc: 0, last: 0, vy: 0, drag: null, g: null, taps: [] })
  const reduced = typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches

  const dismissHint = () => { if (hintRef.current) { hintRef.current = false; setHint(false); writeCatPrefs({ seenHint: true }) } }

  useEffect(() => {
    const s = st.current
    let raf = 0
    const measure = () => { insets.current = readSafeInsets() }
    measure()
    // rotating the phone or switching between gesture and button navigation changes the insets
    const remeasure = () => { measure(); setTimeout(measure, 300) }
    window.addEventListener('resize', remeasure)
    window.addEventListener('orientationchange', remeasure)

    // ---- the floor: the bottom of the screen, above the home indicator and clear of New entry ----
    const bounds = () => {
      const vv = window.visualViewport
      const w = vv ? vv.width : window.innerWidth, h = vv ? vv.height : window.innerHeight
      const { w: CAT_W, h: CAT_H, place } = opts.current
      const ins = insets.current
      const minX = 8 + ins.left
      const maxX = Math.max(minX, w - CAT_W - 8 - ins.right)
      // keep clear of the home indicator / gesture bar / nav buttons, the same way the New entry button does
      let right = maxX
      const floor = Math.max(ins.top, h - CAT_H - CAT_EDGE_GAP - ins.bottom)
      const fab = document.querySelector('.fab-new-note')
      if (fab) {
        const r = fab.getBoundingClientRect()
        // only step aside when the button actually sits on the cat's strip of floor
        if (r.width && r.bottom > floor && r.top < floor + CAT_H) right = Math.min(right, r.left - CAT_W - 10)
      }
      right = Math.max(minX, right)
      // the stretch of floor the cat keeps to, from the Placement setting
      let zl = minX, zr = right
      if (place !== 'all') {
        const span = right - minX, zone = Math.min(span, Math.max(CAT_W * 1.5, span * 0.36))
        const c = minX + span * (place === 'left' ? 0 : place === 'right' ? 1 : 0.5)
        zl = Math.min(right - zone, Math.max(minX, c - zone / 2)); zr = zl + zone
      }
      if (opts.current.move === 'still') {
        // "Any spot": it stays wherever you last dropped it
        const spot = place === 'all' ? (s.x == null ? minX + (right - minX) * 0.25 : Math.min(right, Math.max(minX, s.x))) : place === 'left' ? zl : place === 'right' ? zr : (zl + zr) / 2
        zl = zr = spot
      }
      return { left: zl, right: zr, floorLeft: minX, floorRight: right, minX, maxX, floor, w, h, cw: CAT_W, ch: CAT_H, top: ins.top + 4, keyboard: h < window.innerHeight * 0.72 }
    }

    // ---- ledges: the top edge of each entry card the cat can stand on ----
    const ledgeCache = { at: -1e9, els: [], scroller: null }
    const findScroller = (el) => {
      for (let n = el?.parentElement; n && n !== document.body; n = n.parentElement) {
        const oy = getComputedStyle(n).overflowY
        if ((oy === 'auto' || oy === 'scroll') && n.scrollHeight > n.clientHeight + 1) return n
      }
      return null
    }
    const ledgeEls = (t) => {
      if (t - ledgeCache.at > 400) {
        ledgeCache.at = t
        ledgeCache.els = Array.from(document.querySelectorAll('.note-card')).filter(el => el.offsetParent)
        ledgeCache.scroller = findScroller(ledgeCache.els[0])
      }
      return ledgeCache.els
    }
    // where the cat would stand on this card, or null when it can't (scrolled away, gone, under the floor)
    const ledge = (el, b) => {
      if (!el || !el.isConnected || !el.offsetParent) return null
      const r = el.getBoundingClientRect()
      if (!r.width) return null
      const clip = ledgeCache.scroller?.isConnected ? ledgeCache.scroller.getBoundingClientRect() : null
      if (clip && (r.top < clip.top - 1 || r.top > clip.bottom)) return null
      const y = r.top - b.ch + 2 // paws just on the card's top edge
      if (y < b.top || y > b.floor - 12) return null
      const lo = Math.max(b.minX, r.left + 6), hi = Math.min(b.maxX, r.right - b.cw - 6)
      if (hi < lo) return null
      return { el, y, lo, hi }
    }
    const allLedges = (t, b) => ledgeEls(t).map(el => ledge(el, b)).filter(Boolean)

    const startFall = (ignore) => { s.mode = 'fall'; s.vy = 0; s.surf = null; s.ignore = ignore || null; s.jump = null }
    const land = (el, t, mv) => {
      s.surf = el || null; s.vy = 0; s.ignore = null; s.jump = null
      s.mode = 'sit'; s.frame = 0; s.until = t + (mv.speed ? 900 + Math.random() * 900 : 0)
    }
    // a hop from where the cat is to a card ledge (el) or to the floor (el = null)
    const jumpTo = (el, x1, t, b) => {
      const y1 = el ? ledge(el, b)?.y : b.floor
      if (y1 == null) return false
      const dist = Math.hypot(x1 - s.x, y1 - s.y)
      const rise = Math.max(0, s.y - y1)
      s.jump = { el, x0: s.x, y0: s.y, x1, t0: t, dur: 420 + Math.min(500, dist * 0.9), arc: rise * 0.35 + 36 }
      s.mode = 'jump'; s.dir = x1 >= s.x ? 1 : -1; s.frame = 1
      return true
    }
    // pick somewhere nearby to hop to: a card a row or two up or down, or the floor
    const maybeJump = (t, b, mv) => {
      if (!mv.jump || Math.random() > mv.jump) return false
      const options = allLedges(t, b).filter(L => L.el !== s.surf && s.y - L.y < b.ch * 2.6 + 60 && L.y - s.y < 420)
      if (s.surf) options.push(null) // or back down to the floor
      if (!options.length) return false
      const pick = options[Math.floor(Math.random() * options.length)]
      if (pick) return jumpTo(pick.el, Math.min(pick.hi, Math.max(pick.lo, s.x + (Math.random() - 0.5) * 120)), t, b)
      return jumpTo(null, Math.min(b.right, Math.max(b.left, s.x + s.dir * b.cw * 0.6)), t, b)
    }

    const tick = (t) => {
      const dt = s.last ? Math.min(0.05, (t - s.last) / 1000) : 0
      s.last = t
      const b = bounds()
      const mv = CAT_MOVES[opts.current.move]
      if (s.x == null) { s.x = b.left + (b.right - b.left) * 0.25; s.y = b.floor; s.until = t + 4000; s.surf = null; s.mode = 'walk' }
      if (!s.drag) {
        if (s.mode === 'jump' && s.jump) {
          const j = s.jump
          const target = j.el ? ledge(j.el, b) : { y: b.floor }
          const p = reduced ? 1 : Math.min(1, (t - j.t0) / j.dur)
          if (!target) startFall()
          else if (p >= 1) { s.x = j.x1; s.y = target.y; land(j.el, t, mv) }
          else {
            s.x = j.x0 + (j.x1 - j.x0) * p
            s.y = j.y0 + (target.y - j.y0) * p - j.arc * 4 * p * (1 - p)
          }
        } else if (s.mode === 'fall' || (!s.surf && s.y < b.floor - 0.5)) {
          // dropped or stepped off: fall until a card's top edge or the floor catches it
          s.mode = 'fall'
          s.vy += 2200 * dt
          const ny = reduced ? b.floor : s.y + s.vy * dt
          let best = null
          for (const L of allLedges(t, b)) {
            if (L.el === s.ignore) continue
            if (s.x + b.cw * 0.5 < L.lo - 4 || s.x > L.hi + b.cw * 0.5 + 4) continue
            if (L.y >= s.y - 0.5 && L.y <= ny && (!best || L.y < best.y)) best = L
          }
          s.frame = 1
          if (best) { s.y = best.y; s.x = Math.min(best.hi, Math.max(best.lo, s.x)); land(best.el, t, mv) }
          else if (ny >= b.floor) { s.y = b.floor; land(null, t, mv) }
          else s.y = ny
        } else {
          // standing on a card or on the floor
          let lo = b.left, hi = b.right, onCard = false
          if (s.surf) {
            const L = ledge(s.surf, b)
            if (!L) { startFall(s.surf); raf = requestAnimationFrame(tick); return } // the card scrolled away under its paws
            s.y = L.y; lo = L.lo; hi = L.hi; onCard = true
          } else s.y = b.floor
          // on the floor it keeps to its Placement stretch; on a card it can use the whole card
          const outside = !onCard && (s.x > hi + 0.5 || s.x < lo - 0.5)
          if (onCard) s.x = Math.min(hi, Math.max(lo, s.x))
          if (outside && !reduced) { s.mode = 'walk'; s.dir = s.x > hi ? -1 : 1; s.until = Math.max(s.until, t + 1500); s.home = true }
          const canRoam = mv.speed > 0 && hi - lo > 1
          if (s.mode === 'walk' && !reduced && (outside || canRoam)) {
            s.x += s.dir * (outside ? 70 : mv.speed) * dt
            if (outside) {
              // walking back to its spot: stop right at the edge instead of overshooting
              if (s.dir < 0 && s.x <= hi) s.x = hi
              if (s.dir > 0 && s.x >= lo) s.x = lo
            } else if (s.x <= lo || s.x >= hi) {
              s.x = s.x <= lo ? lo : hi
              // at the end of a card it sometimes hops down instead of turning round
              if (onCard && Math.random() < 0.35) {
                const fx = Math.min(b.maxX, Math.max(b.minX, s.x + s.dir * b.cw * 0.7))
                if (!jumpTo(null, Math.min(b.floorRight, Math.max(b.floorLeft, fx)), t, b)) startFall(s.surf)
              } else s.dir = s.x <= lo ? 1 : -1
            }
            s.acc += dt
            if (s.acc >= CAT_STEP_S) { s.acc = 0; s.frame ^= 1 }
            if (!outside && s.home) { s.home = false; if (!canRoam) { s.mode = 'sit'; s.until = Infinity } }
            if (s.mode === 'walk' && canRoam && t > s.until) {
              if (maybeJump(t, b, mv)) { /* off it goes */ }
              else if (Math.random() < mv.sitChance) { s.mode = 'sit'; s.until = t + mv.sitMin + Math.random() * mv.sitRand }
              else s.until = t + mv.walkMin + Math.random() * mv.walkRand
            }
          } else {
            s.frame = 0
            if (s.mode === 'walk') s.mode = 'sit'
            if (!reduced && mv.speed > 0 && t > s.until) {
              if (!maybeJump(t, b, mv) && canRoam) { s.mode = 'walk'; if (Math.random() < 0.4) s.dir *= -1; s.until = t + mv.walkMin + Math.random() * (mv.walkRand + 1000) }
              else if (s.mode === 'sit') s.until = t + 1500
            }
          }
          if (s.mode !== 'jump' && s.mode !== 'fall' && (reduced || s.x < 0 || s.x > b.w - b.cw)) s.x = Math.min(hi, Math.max(lo, s.x))
        }
      }
      const wrap = wrapRef.current, body = bodyRef.current
      if (wrap && body) {
        wrap.style.transform = `translate3d(${Math.round(s.x)}px, ${Math.round(s.y)}px, 0)`
        wrap.style.visibility = b.keyboard ? 'hidden' : ''
        wrap.classList.toggle('hc-right', s.x > b.w / 2)
        wrap.classList.toggle('hc-low', s.y < b.ch + 60) // near the top: show bubbles below it instead
        body.style.backgroundPosition = `${-s.frame * b.cw}px 0`
        body.style.transform = s.dir > 0 ? 'scaleX(-1)' : ''
      }
      raf = requestAnimationFrame(tick)
    }
    const start = () => { cancelAnimationFrame(raf); s.last = 0; raf = requestAnimationFrame(tick) }
    const onVis = () => { if (document.hidden) cancelAnimationFrame(raf); else start() }
    start()
    document.addEventListener('visibilitychange', onVis)
    const h = hintRef.current ? setTimeout(dismissHint, 5000) : 0
    return () => { cancelAnimationFrame(raf); document.removeEventListener('visibilitychange', onVis); window.removeEventListener('resize', remeasure); window.removeEventListener('orientationchange', remeasure); clearTimeout(h); clearTimeout(s.g?.press) }
  }, []) // eslint-disable-line react-hooks/exhaustive-deps

  const addFx = (items) => {
    const now = Date.now()
    const made = items.map((it, i) => ({ id: now + '-' + i + '-' + Math.random(), ...it }))
    setFx(f => [...f, ...made])
    setTimeout(() => setFx(f => f.filter(x => !made.includes(x))), 1300)
  }
  const pet = () => {
    const s = st.current
    if (s.mode === 'jump' || s.mode === 'fall') return // mid-air: no petting
    s.mode = 'sit'; s.until = performance.now() + (CAT_MOVES[opts.current.move].speed ? 2200 : 0); s.frame = 0
    setHop(h => h + 1)
    try { navigator.vibrate?.(8) } catch { /* not supported */ }
    const now = Date.now()
    s.taps = [...s.taps.filter(t => now - t < 1500), now]
    if (s.taps.length >= 3) {
      s.taps = []
      addFx([{ kind: 'purr', text: 'Purrr\u2026' }, { kind: 'heart', dx: -14, delay: 0 }, { kind: 'heart', dx: 4, delay: 120 }, { kind: 'heart', dx: 20, delay: 240 }])
    } else addFx([{ kind: 'heart', dx: 0, delay: 0 }])
  }

  const onPointerDown = (e) => {
    if (e.button && e.button !== 0) return
    try { e.currentTarget.setPointerCapture?.(e.pointerId) } catch { /* the pointer already ended */ }
    const s = st.current
    const g = { id: e.pointerId, sx: e.clientX, sy: e.clientY, ox: s.x, oy: s.y, moved: false, held: false }
    g.press = setTimeout(() => { g.held = true; try { navigator.vibrate?.(12) } catch { /* not supported */ } onHide() }, 550)
    s.g = g
  }
  const onPointerMove = (e) => {
    const s = st.current, g = s.g
    if (!g || g.id !== e.pointerId || g.held) return
    const dx = e.clientX - g.sx, dy = e.clientY - g.sy
    if (!g.moved && Math.hypot(dx, dy) < 8) return
    if (!g.moved) { g.moved = true; clearTimeout(g.press); s.drag = true; setHeld(true); dismissHint() }
    const vv = window.visualViewport
    const w = vv ? vv.width : window.innerWidth, h = vv ? vv.height : window.innerHeight
    const ins = insets.current
    s.x = Math.min(w - CAT_W - 4 - ins.right, Math.max(4 + ins.left, g.ox + dx))
    s.y = Math.min(h - CAT_H - CAT_EDGE_GAP - ins.bottom, Math.max(4 + ins.top, g.oy + dy))
    s.surf = null; s.jump = null; s.mode = 'fall' // picked up: when you let go it drops onto whatever is below
    s.frame = 1
  }
  const endGesture = () => {
    const s = st.current
    if (s.g) clearTimeout(s.g.press)
    if (s.drag) { s.mode = 'fall'; s.surf = null; s.ignore = null; s.jump = null }
    s.g = null; s.drag = null; s.vy = 0
    setHeld(false)
  }
  const onPointerUp = (e) => {
    const s = st.current, g = s.g
    if (!g || g.id !== e.pointerId) return
    if (!g.moved && !g.held) { pet(); dismissHint() }
    endGesture()
  }

  return (
    <div ref={wrapRef} className={'hc' + (held ? ' is-held' : '')} style={{ width: CAT_W, height: CAT_H }}>
      {hint && <div className="hc-hint" role="status">Tap to pet me, drag me, or hold to hide</div>}
      {fx.map(f => f.kind === 'purr'
        ? <div key={f.id} className="hc-purr" aria-hidden="true">{f.text}</div>
        : <div key={f.id} className="hc-heart" aria-hidden="true" style={{ left: `calc(50% + ${f.dx}px)`, animationDelay: `${f.delay}ms` }}>{'\u2665'}</div>)}
      <div key={hop} className={'hc-hop' + (hop ? ' on' : '')}>
        <div
          ref={bodyRef}
          className="hc-body"
          role="button"
          tabIndex={0}
          aria-label="Cat. Tap to pet, drag to move, press and hold to hide."
          title="Cat"
          onPointerDown={onPointerDown}
          onPointerMove={onPointerMove}
          onPointerUp={onPointerUp}
          onPointerCancel={endGesture}
          onContextMenu={(e) => e.preventDefault()}
          onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pet() } }}
          style={{ backgroundImage: `url(${CAT_SPRITE})`, backgroundSize: `${CAT_W * 2}px ${CAT_H}px` }}
        />
      </div>
    </div>
  )
}

// Keeps a menu, sheet or dialog on screen for a moment after it closes, so it can animate out
// instead of vanishing. The wrapper uses display: contents, so it never changes the layout.
function Presence({ show, children, duration = 190 }) {
  const [phase, setPhase] = useState(show ? 'open' : 'gone')
  const [shown, setShown] = useState(show ? children : null)
  if (show && phase !== 'open') setPhase('open')
  if (!show && phase === 'open') setPhase('closing')
  if (show && shown !== children) setShown(children)
  useEffect(() => {
    if (phase !== 'closing') return undefined
    const t = setTimeout(() => setPhase('gone'), duration)
    return () => clearTimeout(t)
  }, [phase, duration])
  if (!show && phase !== 'closing') return null
  return <div className={show ? 'presence' : 'presence is-closing'} aria-hidden={!show || undefined}>{show ? children : shown}</div>
}

function App() {
  // ---- persistence ----
  const [loaded, setLoaded] = useState(false)
  const [files, setFiles] = useState([])
  const [folders, setFolders] = useState(DEFAULT_FOLDERS)
  const [theme, setTheme] = useState('dark')
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false)
  const [mobileSeg, setMobileSeg] = useState('entries')
  const [themeSheetOpen, setThemeSheetOpen] = useState(false) // the big theme picker
  const [colorFolderId, setColorFolderId] = useState(null) // folder whose colour picker is open
  const [foldersEditing, setFoldersEditing] = useState(false) // phone Folders page: Edit mode shows rename/delete
  const [viewPref, setViewPref] = useState('auto')
  const [narrow, setNarrow] = useState(isNarrowNow)
  const isMobile = viewPref === 'mobile' || (viewPref === 'auto' && narrow)
  const framed = isMobile && !narrow // phone layout on a wide window: show it inside a phone frame
  const [gearOpen, setGearOpen] = useState(false)
  const [foldersExpanded, setFoldersExpanded] = useState(true)
  const saveTimer = useRef(null)
  const saveBlockedRef = useRef(false) // set when stored data couldn't be read, so we never overwrite it with an empty app
  const pageRefs = useRef([])
  const stateRef = useRef({})
  const swipeRef = useRef(null)        // the swipe gesture in progress
  const openSwipeRef = useRef(null)    // the row currently held open ({ id, el })
  const lastSwipeAt = useRef(0)
  const pressRef = useRef(null)       // press-and-hold timer for an entry
  const lastLongPress = useRef(0)
  const newEntryRef = useRef(null) // id of an entry just made with New entry, until you leave it

  const [activeId, setActiveId] = useState(null)
  const [activePageIndex, setActivePageIndex] = useState(0)
  const [saveState, setSaveState] = useState('saved')
  const [font, setFont] = useState(FONTS[0])
  const [appView, setAppView] = useState('home')
  const [ribbonTab, setRibbonTab] = useState('Home')
  const [ribbonCollapsed, setRibbonCollapsed] = useState(isNarrowNow)
  const [splashDone, setSplashDone] = useState(false)
  const finishSplash = useCallback(() => setSplashDone(true), [])
  const [titleTyped, setTitleTyped] = useState(false) // lets someone really type "Untitled" as a title
  const [openMenu, setOpenMenu] = useState(null) // which ribbon pop-up menu is open ('fg', 'hl', 'export' ...)
  const [ribbonPeek, setRibbonPeek] = useState(false) // desktop: collapsed ribbon shown temporarily, like Word
  const [dialog, setDialog] = useState(null)
  const [fmt, setFmt] = useState({})
  const dialogResolve = useRef(null)
  const savedRange = useRef(null)
  const [mobileRibbon, setMobileRibbon] = useState(false)
  const [mobileMore, setMobileMore] = useState(false)
  const [mobileFind, setMobileFind] = useState(false)
  const [mSheetTab, setMSheetTab] = useState('Text')
  const [mSymbolsOpen, setMSymbolsOpen] = useState(false)
  const [findText, setFindText] = useState('')
  const [replaceText, setReplaceText] = useState('')
  const [findCase, setFindCase] = useState(false)
  const [findReplace, setFindReplace] = useState(false)
  const [findCount, setFindCount] = useState(0)
  const [findIdx, setFindIdx] = useState(0)
  const matchesRef = useRef([])
  const findInputRef = useRef(null)
  const imageInputRef = useRef(null)
  const [hlColor, setHlColor] = useState('#ffe14d')
  const [fgColor, setFgColor] = useState('#e00000')
  const [search, setSearch] = useState('')
  const [kebabOpen, setKebabOpen] = useState(false)
  const [viewMode, setViewMode] = useState('grid')
  const [sortMode, setSortMode] = useState('recent')
  const [sortDir, setSortDir] = useState('desc')
  const [navFilter, setNavFilter] = useState(NAV.ALL)
  const [selectionMode, setSelectionMode] = useState(false)
  const [selectedIds, setSelectedIds] = useState(() => new Set())
  const [selectionMoveOpen, setSelectionMoveOpen] = useState(false)
  const [selectionMoreOpen, setSelectionMoreOpen] = useState(false)
  const [photoPickerOpen, setPhotoPickerOpen] = useState(false)
  const [toast, setToast] = useState('')
  const [buddyOn, setBuddyOn] = useState(() => !readBuddyPrefs().hidden) // the writing buddy in the editor
  const toggleBuddy = (on, quiet) => { setBuddyOn(on); writeBuddyPrefs({ hidden: !on }); if (!quiet) setToast(on ? 'Writing buddy is back' : 'Writing buddy hidden. Turn it on again from \u22ee More \u203a Writing buddy.') }
  const [buddySize, setBuddySizeState] = useState(() => { const v = readBuddyPrefs().size; return BUDDY_SIZES[v] ? v : 'medium' })
  const setBuddySize = (v) => { setBuddySizeState(v); writeBuddyPrefs({ size: v }) }
  const [buddyReact, setBuddyReactState] = useState(() => readBuddyPrefs().react !== false)
  const setBuddyReact = (on) => { setBuddyReactState(on); writeBuddyPrefs({ react: on }) }
  const [buddySheetOpen, setBuddySheetOpen] = useState(false) // writing buddy settings
  const [catOn, setCatOn] = useState(() => !readCatPrefs().hidden) // the cat on the home screen
  const [catSize, setCatSizeState] = useState(() => { const v = readCatPrefs().size; return CAT_SIZES[v] ? v : 'medium' })
  const setCatSize = (v) => { setCatSizeState(v); writeCatPrefs({ size: v }) }
  const [catMove, setCatMoveState] = useState(() => { const v = readCatPrefs().move; return CAT_MOVES[v] ? v : 'roam' })
  const setCatMove = (v) => { setCatMoveState(v); writeCatPrefs({ move: v }) }
  const [catPlace, setCatPlaceState] = useState(() => { const v = readCatPrefs().place; return CAT_PLACES[v] ? v : 'all' })
  const setCatPlace = (v) => { setCatPlaceState(v); writeCatPrefs({ place: v }) }
  const [catSheetOpen, setCatSheetOpen] = useState(false) // home cat settings
  const toggleCat = (on, quiet) => { if (quiet) { setCatOn(on); writeCatPrefs({ hidden: !on }); return } setCatOn(on); writeCatPrefs({ hidden: !on }); setToast(on ? 'The cat is back' : 'Cat hidden. Turn it on again from \u2699 settings \u203a Home cat.') }
  const [undo, setUndo] = useState(null) // the entry just swiped to Trash, while it can be undone in one tap
  const [zoom, setZoom] = useState(100)
  const [zoomHudOn, setZoomHudOn] = useState(false)
  const zoomRef = useRef(100)
  const zoomHudTimer = useRef(0)
  const [readingView, setReadingView] = useState(false)
  const persistContentRef = useRef(null)
  const [pagesView, setPagesView] = useState(false) // phone: false = normal view (screen-wide pages), true = Page layout (real-size pages, like Word's Print Layout)
  const canvasRef = useRef(null)
  const [spellCheckOn, setSpellCheckOn] = useState(false)
  const kebabRef = useRef(null)
  const gearRef = useRef(null)
  const photoPickerRef = useRef(null)
  const importInputRef = useRef(null)

  const [editingFolderId, setEditingFolderId] = useState(null)
  const [editingFolderName, setEditingFolderName] = useState('')
  const [profileName] = useState('Guest')
  const [profileMenuOpen, setProfileMenuOpen] = useState(false)
  const profileRef = useRef(null)

  const active = files.find(f => f.id === activeId) ?? files[0]
  const activePages = pagesOf(active)
  const isFolderView = folders.some(f => f.id === navFilter)
  const isTrashView = navFilter === NAV.TRASH
  // keep the latest values handy for event handlers and timers (updated after each render, before effects run)
  useLayoutEffect(() => {
    stateRef.current = { files, folders, theme, sidebarCollapsed, foldersExpanded, activeId, activePages, viewPref }
  })

  // the screen state that only exists in one layout is reset whenever the layout flips
  const resetForLayout = (mobile) => {
    setRibbonCollapsed(mobile)
    setRibbonPeek(false)
    setMobileRibbon(false)
    setMobileMore(false)
    setMobileFind(false)
    if (!mobile) setMobileSeg('entries')
  }

  // phone: keep the chosen folder's chip visible in the scrolling chip row
  useEffect(() => {
    if (appView !== 'home' || mobileSeg !== 'entries') return
    document.querySelector('.m-chips .m-chip.on')?.scrollIntoView?.({ inline: 'center', block: 'nearest' })
  }, [navFilter, mobileSeg, appView])

  // Page layout on a phone: Samsung Notes-style A4 pages that fill the screen width
  const pagesActive = isMobile && !pagesView // phone, normal view: A4 sheets as wide as the screen
  const wordLayout = isMobile && pagesView // phone, Page layout: real A4 sheets shrunk to fit, like Word's Print Layout
  const [fitScale, setFitScale] = useState(1)
  const [sheetW, setSheetW] = useState(0) // phone normal view: page width at 100%, so pinch zoom enlarges the whole page
  // one way to change zoom: snaps to 5%, stays within 50-200%, flashes the % badge
  const changeZoom = useCallback((next) => {
    setZoom(prev => {
      const raw = typeof next === 'function' ? next(prev) : next
      return Math.max(50, Math.min(200, Math.round(raw / 5) * 5))
    })
    setZoomHudOn(true)
    clearTimeout(zoomHudTimer.current)
    zoomHudTimer.current = setTimeout(() => setZoomHudOn(false), 900)
  }, [])

  // Keep the toolbar in step with the text under the cursor, like Word does: B / I / U, lists, alignment,
  // heading style, font and size light up, Cut / Copy know whether something is selected, and Undo / Redo
  // grey out when there is nothing left to undo or redo.
  const readFmtRef = useRef(() => {})
  const undoArmedRef = useRef(false) // the browser's undo list can still hold the previous entry's edits, so wait for a real edit
  useEffect(() => { undoArmedRef.current = false; readFmtRef.current() }, [activeId, appView])
  // New entry: put the cursor on the first page so you can start typing straight away
  useEffect(() => {
    if (appView !== 'editor' || newEntryRef.current !== activeId) return undefined
    const t = setTimeout(() => {
      const el = pageRefs.current[0]
      if (!el || newEntryRef.current !== activeId || document.activeElement?.closest?.('input, textarea, [contenteditable="true"]')) return
      el.focus({ preventScroll: true })
      const r = document.createRange(); r.selectNodeContents(el); r.collapse(true)
      const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r)
    }, 350)
    return () => clearTimeout(t)
  }, [appView, activeId])
  useEffect(() => {
    const read = () => {
      const q = (c) => { try { return document.queryCommandState(c) } catch { return false } }
      const v = (c) => { try { return String(document.queryCommandValue(c) || '') } catch { return '' } }
      const en = (c) => { try { return document.queryCommandEnabled(c) } catch { return false } }
      const sel = window.getSelection()
      const editors = pageRefs.current.filter(Boolean)
      const inEditor = !!sel && sel.rangeCount > 0 && editors.some(el => el.contains(sel.anchorNode))
      const next = {
        hasSel: inEditor && !sel.isCollapsed,
        undo: undoArmedRef.current && en('undo'),
        redo: undoArmedRef.current && en('redo'),
      }
      if (inEditor) {
        const first = (x) => x.split(',')[0].replace(/["']/g, '').trim().toLowerCase()
        const name = first(v('fontName'))
        const block = v('formatBlock').toLowerCase().replace(/[<>]/g, '')
        const size = v('fontSize')
        Object.assign(next, {
          bold: q('bold'), italic: q('italic'), underline: q('underline'), strike: q('strikeThrough'),
          sub: q('subscript'), sup: q('superscript'), ul: q('insertUnorderedList'), ol: q('insertOrderedList'),
          justifyLeft: q('justifyLeft'), justifyCenter: q('justifyCenter'), justifyRight: q('justifyRight'), justifyFull: q('justifyFull'),
          block: /^h[1-3]$/.test(block) ? block : 'p',
          fontName: FONTS.find(f => first(f) === name) || '',
          fontSize: SIZES.some(z => z.value === size) ? size : '',
        })
      }
      setFmt(prev => {
        const merged = { ...prev, ...next }
        return Object.keys(merged).every(k => prev[k] === merged[k]) ? prev : merged
      })
    }
    readFmtRef.current = read
    const onInput = (e) => {
      if (e.target?.isContentEditable) undoArmedRef.current = true
      read()
    }
    document.addEventListener('selectionchange', read)
    document.addEventListener('input', onInput, true)
    return () => {
      document.removeEventListener('selectionchange', read)
      document.removeEventListener('input', onInput, true)
    }
  }, [])

  // tint the phone status bar to the active theme
  useEffect(() => {
    const id = requestAnimationFrame(() => {
      const el = document.querySelector('.app')
      if (!el) return
      const c = getComputedStyle(el).getPropertyValue('--panel').trim()
      if (!c) return
      let m = document.querySelector('meta[name="theme-color"]')
      if (!m) { m = document.createElement('meta'); m.name = 'theme-color'; document.head.appendChild(m) }
      m.content = c
    })
    return () => cancelAnimationFrame(id)
  }, [theme, appView])

  useEffect(() => {
    let cancelled = false
    async function load() {
      let finalFiles = [makeFile({ name: 'Untitled' })]
      let finalFolders = DEFAULT_FOLDERS
      let finalTheme = 'dark'
      let finalCollapsed = false
      let finalExpanded = true
      let finalView = 'auto'
      let parsed = null
      let loadMessage = ''
      const res = await readKey(STORAGE_KEY)
      if (res.value) {
        try { parsed = parseSaved(res.value) } catch { /* unreadable: fall back to a backup below */ }
      }
      if (!parsed && (res.value || res.error)) {
        // The saved data exists but could not be read. Never start over silently: try the backups first.
        if (res.value) { try { await writeKey(CORRUPT_KEY, res.value) } catch { /* keep going */ } }
        for (const key of [BACKUP_KEY, PRE_UPDATE_KEY]) {
          const b = await readKey(key)
          if (!b.value) continue
          try { parsed = parseSaved(b.value); loadMessage = 'Restored your notes from a backup'; break } catch { /* next backup */ }
        }
        if (!parsed) {
          // nothing readable: run with a blank page but do NOT overwrite what is stored
          saveBlockedRef.current = true
          loadMessage = "Couldn't read your saved notes. Saving is paused so nothing gets overwritten."
        }
      }
      if (parsed) {
        // first launch after an update: keep a copy of the data exactly as the previous version left it
        if (parsed.appVersion !== APP_VERSION && res.value) {
          try { await writeKey(PRE_UPDATE_KEY, res.value) } catch { /* best effort */ }
        }
        if (Array.isArray(parsed.files) && parsed.files.length) finalFiles = parsed.files.map(normalizeFile)
        if (Array.isArray(parsed.folders)) {
          const cleaned = parsed.folders
            .filter(f => f && typeof f.id === 'string' && typeof f.name === 'string')
            .map((f, i) => ({ ...f, color: f.color || colorForIndex(i) }))
          if (cleaned.length) finalFolders = cleaned
        }
        if (parsed.theme && THEMES.includes(parsed.theme)) finalTheme = parsed.theme
        if (typeof parsed.sidebarCollapsed === 'boolean') finalCollapsed = parsed.sidebarCollapsed
        if (typeof parsed.foldersExpanded === 'boolean') finalExpanded = parsed.foldersExpanded
      }
      // notes pointing at a folder that no longer exists would vanish from every folder: re-home them
      // entries in Recently deleted for more than 30 days are removed for good
      const purgeBefore = Date.now() - KEEP_DELETED_DAYS * DAY_MS
      const kept = finalFiles.filter(f => !(f.trashed && (f.trashedAt ?? f.updatedAt ?? Date.now()) < purgeBefore))
      finalFiles = kept.length ? kept : [makeFile({ name: 'Untitled' })]
      const knownFolders = new Set(finalFolders.map(f => f.id))
      finalFiles = finalFiles.map(f => (knownFolders.has(f.folder) ? f : { ...f, folder: finalFolders[0].id }))
      if (!cancelled) {
        setFiles(finalFiles)
        setFolders(finalFolders)
        setTheme(finalTheme)
        setSidebarCollapsed(finalCollapsed)
        setFoldersExpanded(finalExpanded)
        setViewPref(finalView)
        resetForLayout(finalView === 'mobile' || (finalView === 'auto' && isNarrowNow()))
        setActiveId(finalFiles[0].id)
        setLoaded(true)
        if (loadMessage) setToast(loadMessage)
      }
    }
    load()
    return () => { cancelled = true }
  }, [])

  // ---- system Back: Android back button / swipe-back gesture, browser Back ----
  // The app is one page, so without this the gesture leaves the app. While anything can be "stepped back"
  // from (a menu, a dialog, an open entry, a folder...) we keep one extra history entry; Back pops it and
  // closes the top-most layer instead. At the home screen there is nothing to close, so Back exits as usual.
  const backLayersRef = useRef([])
  const backGuardRef = useRef({ armed: false, skipPop: false, pending: false })
  const [, setBackTick] = useState(0)
  useEffect(() => {
    const onPop = () => {
      const g = backGuardRef.current
      g.armed = false
      g.pending = false
      if (g.skipPop) { g.skipPop = false; setBackTick(t => t + 1); return }
      const layers = backLayersRef.current
      if (layers.length) layers[layers.length - 1]()
    }
    window.addEventListener('popstate', onPop)
    return () => window.removeEventListener('popstate', onPop)
  }, [])
  // Native app (Android gesture / hardware Back): the Capacitor App plugin delivers Back to us directly, which is
  // far more reliable than browser-history tricks inside a WebView. With a listener registered Capacitor no longer
  // closes the app by itself, so we close the top-most layer and only exit from the bare home screen.
  const isNative = Capacitor.isNativePlatform()
  useEffect(() => {
    if (!isNative) return undefined
    let cancelled = false
    let handle = null
    import('@capacitor/app').then(({ App: CapApp }) => {
      CapApp.addListener('backButton', () => {
        const layers = backLayersRef.current
        if (layers.length) layers[layers.length - 1]()
        else CapApp.exitApp()
      }).then(h => { if (cancelled) h.remove(); else handle = h })
    }).catch(() => { /* plugin missing: fall back to the history-based Back below */ })
    return () => { cancelled = true; if (handle) handle.remove() }
  }, [isNative])
  useEffect(() => {
    if (isNative) return
    const g = backGuardRef.current
    const n = backLayersRef.current.length
    if (n > 0 && !g.armed && !g.pending) {
      try { window.history.pushState({ wsBack: true }, ''); g.armed = true } catch { /* no history here */ }
    } else if (n === 0 && g.armed) {
      // closed with the on-screen buttons: drop the extra entry quietly. Mark it dropped straight away, because
      // the screen re-renders several times before the browser answers, and a second back() would leave the app.
      g.skipPop = true
      g.armed = false
      g.pending = true
      window.history.back()
      setTimeout(() => { if (g.pending) { g.pending = false; g.skipPop = false; setBackTick(t => t + 1) } }, 800)
    }
  })

  useEffect(() => {
    if (!loaded) return
    if (saveTimer.current) clearTimeout(saveTimer.current)
    saveTimer.current = setTimeout(() => {
      if (saveBlockedRef.current) return
      storeSave(STORAGE_KEY, buildSnapshot({ files, folders, theme, sidebarCollapsed, foldersExpanded, viewPref }))
        .then(() => setSaveState('saved'))
        .catch(() => { /* best effort — keep working even if a save fails */ })
    }, 600)
    return () => clearTimeout(saveTimer.current)
  }, [files, folders, theme, sidebarCollapsed, foldersExpanded, viewPref, loaded])

  // Write right away when the app goes to the background or closes, instead of waiting for the autosave delay
  useEffect(() => {
    const flush = () => {
      if (!loaded || saveBlockedRef.current) return
      const snap = stateRef.current
      if (!snap.files) return
      storeSave(STORAGE_KEY, buildSnapshot(snap)).catch(() => {})
    }
    const onHide = () => { if (document.visibilityState === 'hidden') flush() }
    document.addEventListener('visibilitychange', onHide)
    window.addEventListener('pagehide', flush)
    return () => {
      document.removeEventListener('visibilitychange', onHide)
      window.removeEventListener('pagehide', flush)
    }
  }, [loaded])

  useEffect(() => {
    const bg = THEME_BG[theme] ?? '#ffffff'
    document.documentElement.style.background = bg
    document.body.style.background = bg
  }, [theme])

  useEffect(() => {
    if (!loaded || appView !== 'editor') return
    const all = stateRef.current.files || []
    const cur = all.find(f => f.id === activeId) ?? all[0] // read through the ref so typing doesn't re-run this
    if (!cur) return
    pagesOf(cur).forEach((page, i) => {
      const el = pageRefs.current[i]
      if (!el) return
      if (document.activeElement === el) return
      if (el.innerHTML !== (page.content || '')) el.innerHTML = page.content || ''
    })
  }, [activeId, loaded, appView, activePages.length])

  // ---- auto-pagination: text that runs past the bottom of a page flows onto the next one ----
  const paginateRef = useRef(null)
  const pendingCaretRef = useRef(false)
  const canPaginate = loaded && appView === 'editor' && !!active && !active.locked && !readingView
  useEffect(() => { // a page was added or removed by pagination: put the caret back and let the new page flow on
    if (!pendingCaretRef.current) return
    pendingCaretRef.current = false
    const idx = restoreCaret(pageRefs.current.slice(0, activePages.length))
    if (idx >= 0) setActivePageIndex(idx)
    persistContentRef.current?.()
    paginateRef.current?.({})
  }, [activePages.length])
  useEffect(() => { // opening an entry, or changing the page size / margins / spacing / font: re-flow everything
    if (!canPaginate) return undefined
    const run = () => paginateRef.current?.({ shrink: true })
    const id = requestAnimationFrame(run)
    document.fonts?.ready?.then(run)
    return () => cancelAnimationFrame(id)
  }, [canPaginate, activeId, active?.orientation, active?.margins, active?.lineSpacing, active?.columns, active?.pageBorder, font, theme, pagesView, isMobile, pagesActive])
  useEffect(() => { // a picture finishing loading makes its page taller
    if (!canPaginate) return undefined
    const onLoad = (e) => { if (e.target?.tagName === 'IMG' && e.target.closest?.('.canvas-input')) paginateRef.current?.({}) }
    document.addEventListener('load', onLoad, true)
    return () => document.removeEventListener('load', onLoad, true)
  }, [canPaginate])

  useEffect(() => {
    if (!gearOpen) return
    const onDown = (e) => { if (gearRef.current && !gearRef.current.contains(e.target)) setGearOpen(false) }
    const onKey = (e) => { if (e.key === 'Escape') setGearOpen(false) }
    window.addEventListener('mousedown', onDown)
    window.addEventListener('keydown', onKey)
    return () => { window.removeEventListener('mousedown', onDown); window.removeEventListener('keydown', onKey) }
  }, [gearOpen])

  useEffect(() => {
    if (!window.matchMedia) return
    const mq = window.matchMedia(NARROW_QUERY)
    const onChange = () => {
      setNarrow(mq.matches)
      // only an automatic layout follows the window; a forced one stays put
      if (stateRef.current.viewPref === 'auto') resetForLayout(mq.matches)
    }
    mq.addEventListener?.('change', onChange)
    return () => mq.removeEventListener?.('change', onChange)
  }, [])

  useEffect(() => {
    if (!kebabOpen) return
    const onClick = (e) => { if (kebabRef.current && !kebabRef.current.contains(e.target)) setKebabOpen(false) }
    window.addEventListener('mousedown', onClick)
    return () => window.removeEventListener('mousedown', onClick)
  }, [kebabOpen])

  useEffect(() => {
    if (!photoPickerOpen) return
    const onClick = (e) => { if (photoPickerRef.current && !photoPickerRef.current.contains(e.target)) setPhotoPickerOpen(false) }
    window.addEventListener('mousedown', onClick)
    return () => window.removeEventListener('mousedown', onClick)
  }, [photoPickerOpen])

  useEffect(() => {
    if (!profileMenuOpen) return
    const onClick = (e) => { if (profileRef.current && !profileRef.current.contains(e.target)) setProfileMenuOpen(false) }
    window.addEventListener('mousedown', onClick)
    return () => window.removeEventListener('mousedown', onClick)
  }, [profileMenuOpen])

  // Like Word: a tap or click outside the More menu or the ribbon closes it (Esc does too).
  // We wait for the pointer to lift in about the same spot, so scrolling the page doesn't close anything.
  useEffect(() => {
    if (!mobileMore && !mobileRibbon && !ribbonPeek) return
    let start = null
    const onDown = (e) => { start = { x: e.clientX, y: e.clientY, target: e.target } }
    const onUp = (e) => {
      const s = start
      start = null
      if (!s || Math.hypot(e.clientX - s.x, e.clientY - s.y) > 10) return
      const inside = (selector) => !!s.target.closest?.(selector)
      if (inside('.dlg-backdrop')) return // a dialog opened from the menu handles its own clicks
      if (!inside('.m-word-more-wrap')) setMobileMore(false)
      // the toolbars that open or work alongside the ribbon don't count as "outside"
      const onPhone = window.matchMedia?.('(max-width: 720px)').matches
      if (!inside('.word-ribbon, .m-word-bar, .m-format, .m-sheet, .find-panel') && !(onPhone && inside('.canvas'))) { setMobileRibbon(false); setRibbonPeek(false) }
    }
    const onKey = (e) => {
      if (e.key !== 'Escape') return
      setMobileMore(false); setMobileRibbon(false); setRibbonPeek(false)
    }
    // capture phase, so elements that stop propagation can't block it
    window.addEventListener('pointerdown', onDown, true)
    window.addEventListener('pointerup', onUp, true)
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('pointerdown', onDown, true)
      window.removeEventListener('pointerup', onUp, true)
      window.removeEventListener('keydown', onKey)
    }
  }, [mobileMore, mobileRibbon, ribbonPeek])

  // a ribbon pop-up closes when you click elsewhere or press Esc
  useEffect(() => {
    if (!openMenu) return undefined
    const onDown = (e) => { if (!e.target.closest?.('.ribbon-pop, [data-ribbon-menu]')) setOpenMenu(null) }
    const onKey = (e) => { if (e.key === 'Escape') { e.stopPropagation(); setOpenMenu(null) } }
    document.addEventListener('pointerdown', onDown, true)
    document.addEventListener('keydown', onKey, true)
    return () => { document.removeEventListener('pointerdown', onDown, true); document.removeEventListener('keydown', onKey, true) }
  }, [openMenu])

  useEffect(() => {
    if (!toast || !splashDone) return // don't let a startup warning time out behind the loading screen
    const t = setTimeout(() => setToast(''), 2200)
    return () => clearTimeout(t)
  }, [toast, splashDone])

  useEffect(() => {
    if (!undo) return
    const t = setTimeout(() => setUndo(null), 6000)
    return () => clearTimeout(t)
  }, [undo])

  useEffect(() => {
    if (!selectionMoveOpen && !selectionMoreOpen) return
    const onKey = (e) => { if (e.key === 'Escape') { setSelectionMoveOpen(false); setSelectionMoreOpen(false) } }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [selectionMoveOpen, selectionMoreOpen])

  const collectPagesFromDom = (file) => {
    const current = pagesOf(file)
    return current.map((p, i) => ({
      ...p,
      content: pageRefs.current[i]?.innerHTML ?? p.content ?? '',
    }))
  }

  const persistContent = () => {
    const id = stateRef.current.activeId
    if (!id) return
    const cur = stateRef.current.files?.find(f => f.id === id)
    setFiles(prev => prev.map(f => {
      if (f.id !== id) return f
      const pages = collectPagesFromDom(f)
      if (!pagesDiffer(pagesOf(f), pages)) return f // nothing was actually edited: keep the old date
      return { ...f, pages, content: pages.map(p => p.content).join(''), updatedAt: Date.now() }
    }))
    if (!cur || pagesDiffer(pagesOf(cur), collectPagesFromDom(cur))) setSaveState('unsaved')
  }

  useLayoutEffect(() => { persistContentRef.current = persistContent })

  const paginate = ({ shrink = false } = {}) => {
    if (!canPaginate || !active) return
    const count = activePages.length
    const els = pageRefs.current.slice(0, count)
    if (els.length !== count) return
    const res = paginateDom(els, { landscape: active.orientation === 'landscape', shrink, a4: isMobile })
    if (!res.changed && res.created === null && !res.removed.length) { restoreCaret(els); return }
    const id = activeId
    setFiles(prev => prev.map(f => {
      if (f.id !== id) return f
      let pages = collectPagesFromDom(f).filter((_, i) => !res.removed.includes(i))
      if (res.created !== null) pages = [...pages, makePage(res.created)]
      return { ...f, pages, content: pages.map(p => p.content).join(''), updatedAt: Date.now() }
    }))
    setSaveState('unsaved')
    if (res.created !== null || res.removed.length) {
      pendingCaretRef.current = true
      if (res.removed.length) setActivePageIndex(i => Math.min(i, count - res.removed.length - 1))
    } else {
      const idx = restoreCaret(els)
      if (idx >= 0) setActivePageIndex(idx)
    }
  }
  useLayoutEffect(() => { paginateRef.current = paginate })

  const saveDocument = async ({ leaving = false } = {}) => {
    const snap = stateRef.current
    const id = snap.activeId
    let discarded = false
    const nextFiles = (snap.files || []).map(f => {
      if (f.id !== id) return normalizeFile(f)
      const pages = collectPagesFromDom(f)
      // a new entry closed without a title or any words isn't kept, so blank "Untitled" cards don't pile up
      if (leaving && newEntryRef.current === id && isDefaultName(f.name)
        && !pages.some(pg => plainText(pg.content || '') || /<(img|table|hr)\b/i.test(pg.content || ''))) {
        discarded = true
        return null
      }
      if (!pagesDiffer(pagesOf(f), pages)) return normalizeFile(f) // only viewed: leave the modified date alone
      return { ...f, pages, content: pages.map(p => p.content).join(''), updatedAt: Date.now() }
    }).filter(Boolean)
    if (leaving) newEntryRef.current = null
    setFiles(nextFiles)
    if (saveBlockedRef.current) { setToast("Saving is paused: your saved notes couldn't be read"); return }
    try {
      await storeSave(STORAGE_KEY, buildSnapshot(snap, nextFiles))
      setSaveState('saved')
      setToast(discarded ? 'Empty entry discarded' : 'Saved')
    } catch {
      setToast("Couldn't save")
    }
  }

  const getEditor = () => pageRefs.current[activePageIndex] ?? pageRefs.current[0]
  const scrollToMatch = (i) => {
    const m = matchesRef.current[i]
    if (!m) return
    const el = m.node.parentElement
    el?.scrollIntoView({ block: 'center', behavior: 'smooth' })
    if (!(window.CSS?.highlights && typeof Highlight !== 'undefined')) {
      const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(rangeOf(m)) // old webviews: show the match as a selection
    }
  }
  const stepFind = (dir) => {
    const n = matchesRef.current.length
    if (!n) return
    const next = (Math.min(findIdx, n - 1) + dir + n) % n
    setFindIdx(next)
    scrollToMatch(next)
  }
  const openFind = (withReplace = false) => {
    const sel = window.getSelection()
    const picked = sel && sel.rangeCount && !sel.isCollapsed && getEditor()?.contains(sel.anchorNode) ? sel.toString() : ''
    if (picked && picked.length < 80 && !picked.includes('\n')) { setFindText(picked); setFindIdx(0) }
    setFindReplace(r => withReplace || r)
    setMobileFind(true)
    setMobileMore(false)
    setTimeout(() => { findInputRef.current?.focus(); findInputRef.current?.select() }, 0)
  }
  const closeFind = () => { setMobileFind(false); setFindText(''); setFindIdx(0); setReplaceText(''); setFindReplace(false); clearFindHighlights() }

  // keep match list + highlights in sync with the search text and the document
  useEffect(() => {
    matchesRef.current = mobileFind && findText ? collectMatches(pageRefs.current, findText, findCase) : []
    setFindCount(matchesRef.current.length)
    const list = matchesRef.current
    if (!list.length) { clearFindHighlights(); return }
    const idx = Math.min(findIdx, list.length - 1) // findIdx can run past the end after an edit; clamp instead of storing it again
    try {
      if (window.CSS?.highlights && typeof Highlight !== 'undefined') {
        window.CSS.highlights.set('ws-find', new Highlight(...list.map(rangeOf)))
        if (list[idx]) window.CSS.highlights.set('ws-find-current', new Highlight(rangeOf(list[idx])))
        else window.CSS.highlights.delete('ws-find-current')
      }
    } catch { /* highlighting is a nicety */ }
  }, [mobileFind, findText, findCase, findIdx, files, activeId])
  useEffect(() => { // jump to the first match when the search text changes
    if (!mobileFind || !findText) return
    const t = setTimeout(() => scrollToMatch(0), 0)
    return () => clearTimeout(t)
  }, [mobileFind, findText, findCase])

  useEffect(() => {
    const onKey = (e) => {
      const mod = e.ctrlKey || e.metaKey
      const k = e.key.toLowerCase()
      if (mod && k === 's') {
        e.preventDefault()
        saveDocument()
      } else if (mod && !e.shiftKey && !e.altKey && appView === 'editor' && active) {
        if (k === 'f') { e.preventDefault(); openFind(false) }
        else if (k === 'h') { e.preventDefault(); openFind(true) }
        else if (k === 'p') { e.preventDefault(); window.print() }
      }
    }
    window.addEventListener('keydown', onKey)
    window.addEventListener('beforeunload', persistContent)
    return () => {
      window.removeEventListener('keydown', onKey)
      window.removeEventListener('beforeunload', persistContent)
    }
  })

  // keep "current page" in step with what's on screen, so page actions (like
  // Delete page in the phone menu) act on the page the person is looking at
  useEffect(() => {
    if (appView !== 'editor' || typeof IntersectionObserver === 'undefined') return undefined
    const root = canvasRef.current
    if (!root) return undefined
    const visible = new Map()
    const io = new IntersectionObserver((entries) => {
      entries.forEach(e => visible.set(e.target, e.intersectionRect.height))
      let best = -1
      let bestH = 0
      pageRefs.current.forEach((el, i) => {
        const h = visible.get(el?.closest('.canvas-page-wrap')) || 0
        if (h > bestH + 1) { bestH = h; best = i }
      })
      if (best >= 0) setActivePageIndex(prev => (prev === best ? prev : best))
    }, { root, threshold: [0, 0.1, 0.25, 0.4, 0.55, 0.7, 0.85, 1] })
    pageRefs.current.slice(0, activePages.length).forEach(el => {
      const wrap = el?.closest('.canvas-page-wrap')
      if (wrap) io.observe(wrap)
    })
    return () => io.disconnect()
  }, [appView, activeId, activePages.length])

  // Page layout on a phone: a small "2 / 5" bubble shows while scrolling, then fades (like Samsung Notes)
  const [pageHud, setPageHud] = useState(false)
  useEffect(() => {
    if (!isMobile || appView !== 'editor') return undefined
    const el = canvasRef.current
    if (!el) return undefined
    let t
    const onScroll = () => { setPageHud(true); clearTimeout(t); t = setTimeout(() => setPageHud(false), 1100) }
    el.addEventListener('scroll', onScroll, { passive: true })
    return () => { el.removeEventListener('scroll', onScroll); clearTimeout(t); setPageHud(false) }
  }, [isMobile, appView, activeId])

  // Page layout on a phone: shrink the real-size page so its full width fits the screen (pinch zoom works on top of this)
  const pageWidthPx = active?.orientation === 'landscape' ? 1123 : 794
  useEffect(() => {
    if (!wordLayout || appView !== 'editor') return undefined
    const el = canvasRef.current
    if (!el) return undefined
    const fit = () => setFitScale(Math.min(1, Math.max(0.2, (el.clientWidth - 16) / pageWidthPx)))
    const ro = new ResizeObserver(fit)
    ro.observe(el)
    return () => ro.disconnect()
  }, [wordLayout, appView, activeId, pageWidthPx])

  useEffect(() => {
    if (!pagesActive || appView !== 'editor') return undefined
    const el = canvasRef.current
    if (!el) return undefined
    const measure = () => {
      const cs = getComputedStyle(el)
      setSheetW(el.clientWidth - parseFloat(cs.paddingLeft || 0) - parseFloat(cs.paddingRight || 0))
    }
    measure()
    const ro = new ResizeObserver(measure)
    ro.observe(el)
    return () => ro.disconnect()
  }, [pagesActive, appView, activeId, theme])

  useEffect(() => { zoomRef.current = zoom }, [zoom])

  // Backspace at the edge of a page. Phone keyboards often send no usable keydown (key "Unidentified"),
  // so this listens for the native beforeinput event, which every keyboard produces.
  useEffect(() => {
    const ctx = { pageRefs, stateRef, setFiles, setActivePageIndex, setSaveState }
    const onBeforeInput = (e) => { if (e.inputType === 'deleteContentBackward') backspaceAtPageEdge(e, ctx) }
    document.addEventListener('beforeinput', onBeforeInput, true)
    return () => document.removeEventListener('beforeinput', onBeforeInput, true)
  }, [])
  // pinch with two fingers to zoom the page (like Word and Samsung Notes); Ctrl + wheel on a computer.
  // The spot between your fingers stays put while you zoom.
  const pinchRef = useRef(null)
  useEffect(() => {
    const el = canvasRef.current
    if (appView !== 'editor' || !el) return undefined
    const minZoom = pagesActive ? 100 : 50 // screen-wide pages: zooming out past the screen width isn't useful
    let startDist = 0
    let startZoom = 100
    const dist = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY)
    const mid = (t) => {
      const r = el.getBoundingClientRect()
      return { x: (t[0].clientX + t[1].clientX) / 2 - r.left, y: (t[0].clientY + t[1].clientY) / 2 - r.top }
    }
    const onStart = (e) => {
      if (e.touches.length === 2) {
        startDist = dist(e.touches); startZoom = zoomRef.current
        const m = mid(e.touches)
        pinchRef.current = { startZoom, sx: el.scrollLeft + m.x, sy: el.scrollTop + m.y, mx: m.x, my: m.y }
      } else startDist = 0
    }
    const onMove = (e) => {
      if (e.touches.length !== 2 || !startDist) return
      e.preventDefault()
      const m = mid(e.touches)
      if (pinchRef.current) { pinchRef.current.mx = m.x; pinchRef.current.my = m.y }
      changeZoom(Math.max(minZoom, startZoom * (dist(e.touches) / startDist)))
    }
    const onEnd = (e) => { if (e.touches.length < 2) { startDist = 0; pinchRef.current = null } }
    const onWheel = (e) => {
      if (!(e.ctrlKey || e.metaKey)) return
      e.preventDefault()
      changeZoom(z => Math.max(minZoom, z + (e.deltaY < 0 ? 10 : -10)))
    }
    if (zoomRef.current < minZoom) changeZoom(minZoom)
    el.addEventListener('touchstart', onStart, { passive: true })
    el.addEventListener('touchmove', onMove, { passive: false })
    el.addEventListener('touchend', onEnd, { passive: true })
    el.addEventListener('touchcancel', onEnd, { passive: true })
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => {
      el.removeEventListener('touchstart', onStart)
      el.removeEventListener('touchmove', onMove)
      el.removeEventListener('touchend', onEnd)
      el.removeEventListener('touchcancel', onEnd)
      el.removeEventListener('wheel', onWheel)
    }
  }, [appView, activeId, pagesActive, changeZoom])
  useLayoutEffect(() => { // after a pinch step: scroll so the spot under the fingers is still under them
    const p = pinchRef.current
    const el = canvasRef.current
    if (!p || !el || !p.startZoom) return
    const k = zoom / p.startZoom
    el.scrollLeft = p.sx * k - p.mx
    el.scrollTop = p.sy * k - p.my
  }, [zoom])
  // phone: each entry, and each switch between the two page views, opens at 100%
  useEffect(() => { if (isMobile) changeZoom(100) }, [isMobile, activeId, pagesView, changeZoom])

  const cycleTheme = () => setTheme(t => NEXT_THEME[t])


  // ---- in-app dialogs (window.prompt / confirm don't work in Electron or sandboxed webviews) ----
  const closeDialog = (result) => {
    const resolve = dialogResolve.current
    dialogResolve.current = null
    setDialog(null)
    resolve?.(result)
  }
  const openDialog = (cfg) => new Promise((resolve) => {
    dialogResolve.current?.(null)
    dialogResolve.current = resolve
    setDialog({ ...cfg, values: (cfg.fields || []).map(f => f.defaultValue ?? '') })
  })
  // resolves to an array of field values, or null if cancelled
  const askFields = (title, fields, opts = {}) => openDialog({ kind: 'form', title, fields, ...opts })
  // resolves to a string, or null if cancelled
  const askText = async (title, defaultValue = '', opts = {}) => {
    const r = await askFields(title, [{ label: opts.label || title, defaultValue, placeholder: opts.placeholder, multiline: opts.multiline }], opts)
    return r ? r[0] : null
  }
  // resolves to true / false
  const askConfirm = (title, message, opts = {}) => openDialog({ kind: 'confirm', title, message, ...opts })

  // keep the text selection across a dialog so inserts land where the cursor was
  const rememberSelection = () => {
    const sel = window.getSelection()
    const ed = getEditor()
    savedRange.current = (sel && sel.rangeCount > 0 && ed && ed.contains(sel.anchorNode)) ? sel.getRangeAt(0).cloneRange() : null
  }
  const restoreSelection = () => {
    getEditor()?.focus()
    const r = savedRange.current
    if (r) {
      const sel = window.getSelection()
      sel.removeAllRanges()
      sel.addRange(r)
    }
  }

  const exec = (command, value = null) => {
    getEditor()?.focus()
    document.execCommand(command, false, value)
    persistContent()
    if (command !== 'undo' && command !== 'redo') undoArmedRef.current = true
    readFmtRef.current()
  }

  const stepFontSize = (dir) => {
    const current = document.queryCommandValue('fontSize') || '3'
    const idx = SIZES.findIndex(s => s.value === current)
    const nextIdx = Math.min(SIZES.length - 1, Math.max(0, (idx === -1 ? 2 : idx) + dir))
    exec('fontSize', SIZES[nextIdx].value)
  }

  const changeCase = () => {
    const sel = window.getSelection()
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) { setToast('Select some text first'); return }
    const text = sel.toString()
    let next
    if (text === text.toUpperCase()) next = text.toLowerCase()
    else if (text === text.toLowerCase()) next = text.toUpperCase()
    else next = text.replace(/\w\S*/g, w => w[0].toUpperCase() + w.slice(1).toLowerCase())
    exec('insertText', next)
  }

  const applyStyle = (preset) => {
    exec('formatBlock', preset.block)
    setToast(`Applied "${preset.label}"`)
  }

  const insertDate = () => exec('insertText', new Date().toLocaleDateString(undefined, { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' }))
  const insertDivider = () => { exec('insertHorizontalRule'); setToast('Divider added') }

  const insertComment = async () => {
    const sel = window.getSelection()
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) { setToast('Select some text to comment on'); return }
    const selectedText = sel.toString()
    rememberSelection()
    const note = await askText('Add a comment', '', { placeholder: 'Your comment', multiline: true, confirmLabel: 'Add comment' })
    if (!note || !note.trim()) return
    restoreSelection()
    document.execCommand('insertHTML', false, `<mark class="doc-comment" title="${escapeHtml(note.trim())}">${escapeHtml(selectedText)}</mark>`)
    persistContent()
  }

  // phones can't hover, so tapping commented text shows the comment
  const openComment = async (mark) => {
    const remove = await askConfirm('Comment', mark.getAttribute('title') || '(empty comment)', { confirmLabel: 'Remove comment', cancelLabel: 'Close', danger: true })
    if (!remove || !mark.isConnected) return
    mark.replaceWith(...mark.childNodes)
    persistContent()
    setToast('Comment removed')
  }

  const insertTable = async () => {
    rememberSelection()
    const r = await askFields('Insert table', [
      { label: 'Columns (1–12)', defaultValue: '3', inputMode: 'numeric' },
      { label: 'Rows (1–50)', defaultValue: '3', inputMode: 'numeric' },
    ], { confirmLabel: 'Insert' })
    if (!r) return
    const cols = parseInt(r[0], 10), rows = parseInt(r[1], 10)
    if (!cols || !rows) { setToast('Enter whole numbers for columns and rows'); return }
    const c = Math.max(1, Math.min(12, cols)), n = Math.max(1, Math.min(50, rows))
    let rowsHtml = ''
    for (let i = 0; i < n; i++) {
      rowsHtml += '<tr>' + Array.from({ length: c }).map(() => '<td>&nbsp;</td>').join('') + '</tr>'
    }
    restoreSelection()
    exec('insertHTML', `<table class="doc-table"><tbody>${rowsHtml}</tbody></table><p><br></p>`)
  }

  const insertLink = async () => {
    const sel = window.getSelection()
    const hasSelection = !!(sel && sel.rangeCount > 0 && !sel.isCollapsed)
    rememberSelection()
    const fields = [{ label: 'Link URL', defaultValue: 'https://', inputMode: 'url' }]
    if (!hasSelection) fields.push({ label: 'Link text (optional)', placeholder: 'Same as the URL' })
    const r = await askFields('Insert link', fields, { confirmLabel: 'Insert' })
    if (!r) return
    const url = r[0].trim()
    if (!url || url === 'https://') return
    restoreSelection()
    if (hasSelection) {
      document.execCommand('createLink', false, url)
    } else {
      const label = (r[1] || '').trim() || url
      document.execCommand('insertHTML', false, `<a href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer">${escapeHtml(label)}</a>`)
    }
    persistContent()
  }

  const insertSymbol = (sym) => exec('insertText', sym)
  const insertPageNumber = () => exec('insertText', `Page ${activePageIndex + 1}`)

  const insertTOC = () => {
    if (!active) return
    const entries = []
    pagesOf(active).forEach((_, pageIdx) => {
      const el = pageRefs.current[pageIdx]
      if (!el) return
      el.querySelectorAll('h1, h2, h3').forEach((h, i) => {
        if (!h.id) h.id = `heading-${pageIdx}-${i}-${Math.random().toString(36).slice(2, 8)}`
        entries.push({ id: h.id, text: h.textContent, level: h.tagName })
      })
    })
    if (!entries.length) { setToast('Add some Heading 1/2/3 text first, then insert a TOC'); return }
    const tocHtml = '<div class="doc-toc"><p><strong>Table of Contents</strong></p>' +
      entries.map(e => `<p class="toc-${e.level.toLowerCase()}"><a href="#${e.id}">${escapeHtml(e.text)}</a></p>`).join('') +
      '</div><p><br></p>'
    getEditor()?.focus()
    document.execCommand('insertHTML', false, tocHtml)
    persistContent()
    setToast('Table of contents inserted')
  }

  const insertFootnote = async () => {
    rememberSelection()
    const noteText = await askText('Insert footnote', '', { placeholder: 'Footnote text', multiline: true, confirmLabel: 'Add footnote' })
    if (!noteText || !noteText.trim()) return
    const el = getEditor()
    if (!el) return
    restoreSelection()
    const num = el.querySelectorAll('.footnote-ref').length + 1
    el.focus()
    document.execCommand('insertHTML', false, `<sup class="footnote-ref">${num}</sup>`)
    el.insertAdjacentHTML('beforeend', `<p class="footnote-text"><sup>${num}</sup> ${escapeHtml(noteText)}</p>`)
    persistContent()
    setToast('Footnote added')
  }

  const insertMergeField = async () => {
    rememberSelection()
    const field = await askText('Insert merge field', '', { placeholder: 'e.g. Name', confirmLabel: 'Insert' })
    if (!field || !field.trim()) return
    restoreSelection()
    exec('insertText', `«${field.trim()}»`)
  }

  const finishMerge = async () => {
    if (!active) return
    const html = allHtml(active)
    const fields = Array.from(new Set((html.match(/«([^»]+)»/g) || []).map(s => s.slice(1, -1))))
    if (!fields.length) { setToast('Insert merge fields first (Mailings → Insert Merge Field)'); return }
    const raw = await askText('Finish & merge', '', { label: `One recipient per line. Values comma-separated, in this order: ${fields.join(', ')}`, multiline: true, confirmLabel: 'Create documents' })
    if (!raw) return
    const rows = raw.split('\n').map(r => r.trim()).filter(Boolean)
    if (!rows.length) return
    const folder = active.folder
    const merged = rows.map((row, i) => {
      const values = row.split(',').map(v => v.trim())
      let content = html
      fields.forEach((f, fi) => {
        const re = new RegExp(`«${f}»`, 'g')
        content = content.replace(re, escapeHtml(values[fi] || ''))
      })
      return { ...makeFile({ name: `${active.name || 'Untitled'} — ${values[0] || i + 1}`, folder }), content, pages: [makePage(content)] }
    })
    setFiles(prev => [...merged, ...prev])
    setToast(`Created ${merged.length} merged document${merged.length === 1 ? '' : 's'}`)
  }



  // ---- Find & Replace (Ctrl+F / Ctrl+H) ----
  const canEditText = () => !(active?.locked || readingView)
  const replaceCurrent = () => {
    if (!canEditText()) { setToast('This entry is read-only'); return }
    const m = matchesRef.current[Math.min(findIdx, matchesRef.current.length - 1)]
    if (!m) return
    m.node.nodeValue = m.node.nodeValue.slice(0, m.start) + replaceText + m.node.nodeValue.slice(m.end)
    persistContent()
  }
  const replaceAll = () => {
    if (!canEditText()) { setToast('This entry is read-only'); return }
    const list = matchesRef.current
    if (!list.length) return
    for (let i = list.length - 1; i >= 0; i--) { // back to front so earlier offsets in the same text stay valid
      const m = list[i]
      m.node.nodeValue = m.node.nodeValue.slice(0, m.start) + replaceText + m.node.nodeValue.slice(m.end)
    }
    persistContent()
    setToast(`Replaced ${list.length} ${list.length === 1 ? 'match' : 'matches'}`)
  }

  // ---- clipboard ----
  const pasteFromClipboard = async () => {
    getEditor()?.focus()
    try {
      if (navigator.clipboard?.read) {
        const items = await navigator.clipboard.read()
        for (const item of items) {
          if (item.types.includes('text/html')) {
            const html = await (await item.getType('text/html')).text()
            document.execCommand('insertHTML', false, sanitizeHtml(html))
            persistContent()
            return
          }
        }
      }
      const text = await navigator.clipboard.readText()
      document.execCommand('insertText', false, text)
      persistContent()
    } catch {
      setToast(isMobile ? 'Long-press in the page and tap Paste' : 'Your browser blocked clipboard access. Press Ctrl+V instead.')
    }
  }

  // ---- pictures ----
  const insertPicture = () => { rememberSelection(); imageInputRef.current?.click() }
  const handlePicture = async (e) => {
    const file = e.target.files?.[0]
    e.target.value = ''
    if (!file) return
    if (!file.type.startsWith('image/')) { setToast('Please choose an image file'); return }
    try {
      const url = await downscaleImage(file)
      restoreSelection()
      exec('insertImage', url)
    } catch {
      setToast("Couldn't insert that picture")
    }
  }

  // ---- Word keyboard shortcuts inside the page ----
  const handleEditorKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey
    if (e.key === 'Backspace' && !mod && !e.altKey && !e.shiftKey && backspaceAtPageEdge(e, { pageRefs, stateRef, setFiles, setActivePageIndex, setSaveState })) return
    if (e.key === 'Tab' && !mod) {
      e.preventDefault()
      const inList = document.queryCommandState('insertUnorderedList') || document.queryCommandState('insertOrderedList')
      if (inList) exec(e.shiftKey ? 'outdent' : 'indent')
      else if (e.shiftKey) exec('outdent')
      else exec('insertText', '\u00a0\u00a0\u00a0\u00a0')
      return
    }
    if (!mod) return
    const key = e.key.toLowerCase()
    if (e.altKey) {
      const styles = { Digit0: 'p', Digit1: 'h1', Digit2: 'h2', Digit3: 'h3' }
      if (styles[e.code]) { e.preventDefault(); exec('formatBlock', styles[e.code]) }
      return
    }
    if (e.shiftKey) {
      if (key === 'l') { e.preventDefault(); exec('insertUnorderedList') }
      else if (e.code === 'Period') { e.preventDefault(); stepFontSize(1) }
      else if (e.code === 'Comma') { e.preventDefault(); stepFontSize(-1) }
      else if (e.code === 'Equal') { e.preventDefault(); exec('superscript') }
      return
    }
    if (key === 'e') { e.preventDefault(); exec('justifyCenter') }
    else if (key === 'l') { e.preventDefault(); exec('justifyLeft') }
    else if (key === 'r') { e.preventDefault(); exec('justifyRight') }
    else if (key === 'j') { e.preventDefault(); exec('justifyFull') }
    else if (key === 'k') { e.preventDefault(); insertLink() }
    else if (key === 'y') { e.preventDefault(); exec('redo') }
    else if (e.code === 'Equal') { e.preventDefault(); exec('subscript') }
  }

  const focusBodyStart = () => {
    const el = pageRefs.current[0]
    if (!el || !el.isContentEditable) return
    el.focus()
    const r = document.createRange()
    r.setStart(el, 0)
    r.collapse(true)
    const sel = window.getSelection()
    sel.removeAllRanges()
    sel.addRange(r)
  }

  const showKeyboardShortcuts = () => askConfirm('Keyboard shortcuts', [
    'Ctrl+S  Save',
    'Ctrl+Z / Ctrl+Y  Undo / Redo',
    'Ctrl+B / I / U  Bold / Italic / Underline',
    'Ctrl+F / Ctrl+H  Find / Find and replace',
    'Ctrl+E / L / R / J  Center / Left / Right / Justify',
    'Ctrl+Shift+L  Bulleted list',
    'Ctrl+Alt+1, 2, 3  Heading 1, 2, 3 (Ctrl+Alt+0 for normal text)',
    'Ctrl+Shift+> / <  Bigger / smaller text',
    'Ctrl+K  Insert link',
    'Tab / Shift+Tab  Indent / outdent',
    'Ctrl+P  Print',
  ].join('\n'), { confirmLabel: 'Close', cancelLabel: null })
  const showAbout = () => setToast('Writing Space — a local, private notebook. Nothing leaves this browser.')

  const setAccentColor = (color) => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, accentColor: color } : f)))
  const cyclePageBorder = () => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, pageBorder: f.pageBorder === 'none' ? 'solid' : f.pageBorder === 'solid' ? 'double' : 'none' } : f)))
  const setWatermarkText = async () => {
    const text = await askText('Watermark', active?.watermark || '', { label: 'Watermark text (leave blank to remove)', confirmLabel: 'Apply' })
    if (text === null) return
    setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, watermark: text.trim() } : f)))
  }
  const setMargins = (m) => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, margins: m } : f)))
  const toggleOrientation = () => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, orientation: f.orientation === 'landscape' ? 'portrait' : 'landscape' } : f)))
  const setColumnCount = (n) => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, columns: n } : f)))
  const setLineSpacing = (n) => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, lineSpacing: n } : f)))

  const renameActive = (name) => setFiles(prev => prev.map(f => (f.id === activeId && f.name !== name ? { ...f, name, updatedAt: Date.now() } : f)))
  const setActivePhoto = (photoId) => {
    setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, photo: photoId } : f)))
    setPhotoPickerOpen(false)
  }

  const openFile = (id) => {
    newEntryRef.current = null
    persistContent()
    setActiveId(id)
    setActivePageIndex(0)
    setAppView('editor')
    setRibbonTab('Home')
  }
  const zoomOut = () => changeZoom(z => z - 10)
  const zoomIn = () => changeZoom(z => z + 10)

  const addFile = () => {
    persistContent()
    const folder = isFolderView ? navFilter : (folders[0]?.id ?? DEFAULT_FOLDER)
    const file = makeFile({ name: 'Untitled', folder })
    newEntryRef.current = file.id
    setFiles(prev => [file, ...prev])
    setActiveId(file.id)
    setActivePageIndex(0)
    setAppView('editor')
    setRibbonTab('Home')
    setSaveState('unsaved')
  }

  const addPage = () => {
    if (!active) return
    if (active.locked) { setToast('Unlock this document to add a page'); return }
    const page = makePage()
    setFiles(prev => prev.map(f => {
      if (f.id !== activeId) return f
      const pages = [...collectPagesFromDom(f), page]
      return { ...f, pages, content: pages.map(p => p.content).join(''), updatedAt: Date.now() }
    }))
    const nextIndex = activePages.length
    setActivePageIndex(nextIndex)
    setSaveState('unsaved')
    setToast(`Page ${nextIndex + 1} added`)
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        const el = pageRefs.current[nextIndex]
        el?.scrollIntoView({ behavior: 'smooth', block: 'center' })
        el?.focus()
      })
    })
  }

  const removePage = (index) => {
    if (activePages.length <= 1) { setToast('A document needs at least one page'); return }
    if (active?.locked) return
    const newLength = activePages.length - 1
    setFiles(prev => prev.map(f => {
      if (f.id !== activeId) return f
      const pages = collectPagesFromDom(f).filter((_, i) => i !== index)
      return { ...f, pages, content: pages.map(p => p.content).join(''), updatedAt: Date.now() }
    }))
    setActivePageIndex(prev => {
      const next = index < prev ? prev - 1 : prev
      return Math.max(0, Math.min(next, newLength - 1))
    })
    setSaveState('unsaved')
  }

  // asks first: removing a page throws its text away and can't be undone with Ctrl+Z
  const deletePage = async (index) => {
    if (!active || active.locked) return
    if (activePages.length <= 1) { setToast('A document needs at least one page'); return }
    const preview = snippetOf(activePages[index]?.content || '').slice(0, 70)
    const ok = await askConfirm(
      `Delete page ${index + 1}?`,
      preview
        ? `This page starts with \u201c${preview}${preview.length >= 70 ? '\u2026' : ''}\u201d. It will be removed from the entry.`
        : 'This page is empty and will be removed from the entry.',
      { danger: true, confirmLabel: 'Delete page' },
    )
    if (ok) {
      removePage(index)
      setToast(`Page ${index + 1} deleted`)
    }
  }

  // ---- phone: swipe a row left to delete, right to favourite ----
  const SWIPE_W = 92
  // the action behind a row is only shown while that row is being dragged or held open
  const releaseDir = (el) => {
    const w = el.parentElement
    setTimeout(() => { if (w && openSwipeRef.current?.el !== el && swipeRef.current?.el !== el) delete w.dataset.dir }, 280)
  }
  const closeSwipe = () => {
    const o = openSwipeRef.current
    if (o) { o.el.style.translate = ''; openSwipeRef.current = null; releaseDir(o.el) }
  }
  // slide the card right off the row, close the gap it leaves, then move it to Trash (with Undo)
  const swipeDelete = async (f, el) => {
    const wrap = el?.parentElement
    if (!wrap || el.dataset.deleting) return
    el.dataset.deleting = '1'
    openSwipeRef.current = null
    wrap.dataset.dir = 'left'
    wrap.dataset.armed = '1'
    el.style.transition = ''
    el.style.translate = `${-wrap.offsetWidth - 12}px 0`
    await new Promise(done => setTimeout(done, 230))
    if (isTrashView) {
      const ok = await askConfirm('Delete forever?', `\u201c${cardTitleOf(f)}\u201d will be permanently deleted. This can\u2019t be undone.`, { danger: true, confirmLabel: 'Delete forever' })
      if (!ok) {
        delete el.dataset.deleting
        delete wrap.dataset.armed
        el.style.translate = ''
        releaseDir(el)
        return
      }
    }
    const gap = parseFloat(getComputedStyle(wrap.parentElement).rowGap) || 0
    const collapse = wrap.animate?.(
      [{ height: `${wrap.offsetHeight}px`, opacity: 1 }, { height: '0px', opacity: 0, marginTop: `${-gap}px` }],
      { duration: 200, easing: 'ease-in-out', fill: 'forwards' },
    )
    await collapse?.finished.catch(() => {})
    deleteFile(f.id)
    if (isTrashView) setToast('Deleted forever')
    else { setToast(''); setUndo({ id: f.id, name: cardTitleOf(f) }) }
  }
  // Recently deleted: slide the card right off the row and put the entry back
  const swipeRestore = async (f, el) => {
    const wrap = el?.parentElement
    if (!wrap || el.dataset.deleting) return
    el.dataset.deleting = '1'
    openSwipeRef.current = null
    wrap.dataset.dir = 'right'
    wrap.dataset.armed = '1'
    el.style.transition = ''
    el.style.translate = `${wrap.offsetWidth + 12}px 0`
    await new Promise(done => setTimeout(done, 230))
    try { navigator.vibrate?.(18) } catch { /* not supported */ }
    const gap = parseFloat(getComputedStyle(wrap.parentElement).rowGap) || 0
    const collapse = wrap.animate?.(
      [{ height: `${wrap.offsetHeight}px`, opacity: 1 }, { height: '0px', opacity: 0, marginTop: `${-gap}px` }],
      { duration: 200, easing: 'ease-in-out', fill: 'forwards' },
    )
    await collapse?.finished.catch(() => {})
    restoreWithNote(f)
  }
  // slide the card all the way across, flip the star, then glide back into place
  const swipeStar = async (f, el) => {
    const wrap = el?.parentElement
    if (!wrap || el.dataset.deleting) return
    el.dataset.deleting = '1' // marks the row busy so it ignores touches meanwhile
    openSwipeRef.current = null
    wrap.dataset.dir = 'right'
    wrap.dataset.armed = '1'
    el.style.transition = ''
    el.style.translate = `${wrap.offsetWidth + 12}px 0`
    await new Promise(done => setTimeout(done, 230))
    try { navigator.vibrate?.(18) } catch { /* not supported */ }
    toggleFavorite(f.id)
    setToast(f.favorite ? 'Removed from favorites' : 'Added to favorites')
    await new Promise(done => setTimeout(done, 220)) // a moment to see it land
    el.style.translate = ''
    delete wrap.dataset.armed
    await new Promise(done => setTimeout(done, 280))
    delete el.dataset.deleting
    releaseDir(el)
  }
  const onSwipeStart = (e, id) => {
    if (selectionMode || e.touches.length !== 1 || e.currentTarget.dataset.deleting) return
    if (openSwipeRef.current && openSwipeRef.current.id !== id) closeSwipe()
    const t = e.touches[0]
    const base = openSwipeRef.current?.id === id ? openSwipeRef.current.dx : 0
    swipeRef.current = { id, el: e.currentTarget, x: t.clientX, y: t.clientY, base, dx: base, active: false }
  }
  const onSwipeMove = (e) => {
    const sw = swipeRef.current
    if (!sw) return
    const t = e.touches[0]
    const dx = t.clientX - sw.x
    const dy = t.clientY - sw.y
    if (!sw.active) {
      if (Math.abs(dy) > 10 && Math.abs(dy) > Math.abs(dx)) { swipeRef.current = null; return } // vertical scroll wins
      if (Math.abs(dx) < 10) return
      sw.active = true
      sw.el.style.transition = 'none'
    }
    const width = sw.el.offsetWidth
    sw.dx = Math.max(-width, Math.min(width, sw.base + dx))
    // past halfway, letting go deletes (left) or stars (right): say so, with a small buzz
    const wrap = sw.el.parentElement
    const armed = sw.dx <= -width / 2 || sw.dx >= width / 2
    if (wrap && armed !== !!wrap.dataset.armed) {
      if (armed) { wrap.dataset.armed = '1'; try { navigator.vibrate?.(12) } catch { /* not supported */ } }
      else delete wrap.dataset.armed
    }
    sw.el.style.translate = `${sw.dx}px 0`
    if (sw.dx !== 0 && sw.el.parentElement) sw.el.parentElement.dataset.dir = sw.dx < 0 ? 'left' : 'right'
  }
  const onSwipeEnd = (f) => {
    const sw = swipeRef.current
    swipeRef.current = null
    if (!sw || !sw.active) return
    lastSwipeAt.current = nowMs()
    sw.el.style.transition = ''
    if (sw.dx <= -sw.el.offsetWidth / 2) { swipeDelete(f, sw.el); return }
    if (sw.dx >= sw.el.offsetWidth / 2) { if (isTrashView) swipeRestore(f, sw.el); else swipeStar(f, sw.el); return }
    if (sw.dx < -SWIPE_W / 2) { sw.el.style.translate = `${-SWIPE_W}px 0`; openSwipeRef.current = { id: sw.id, el: sw.el, dx: -SWIPE_W }; return }
    if (sw.dx > SWIPE_W / 2) { sw.el.style.translate = `${SWIPE_W}px 0`; openSwipeRef.current = { id: sw.id, el: sw.el, dx: SWIPE_W }; return }
    sw.el.style.translate = ''
    openSwipeRef.current = null
    releaseDir(sw.el)
  }

  // Press and hold an entry to start selecting (then rename / move / lock / share / delete from the bar)
  const cancelPress = () => {
    if (pressRef.current) { clearTimeout(pressRef.current.timer); pressRef.current = null }
  }
  const startPress = (e, f) => {
    if (selectionMode) return
    cancelPress()
    const pt = e.touches ? e.touches[0] : e
    if (!pt) return
    pressRef.current = {
      x: pt.clientX, y: pt.clientY,
      timer: setTimeout(() => {
        pressRef.current = null
        swipeRef.current = null
        closeSwipe()
        lastLongPress.current = Date.now()
        try { navigator.vibrate?.(15) } catch { /* not supported */ }
        setSelectionMode(true)
        setSelectedIds(new Set([f.id]))
      }, 450),
    }
  }
  const movePress = (e) => {
    const p = pressRef.current
    if (!p) return
    const pt = e.touches ? e.touches[0] : e
    if (Math.abs(pt.clientX - p.x) > 8 || Math.abs(pt.clientY - p.y) > 8) cancelPress()
  }

  const deleteFile = (id) => {
    if (isTrashView) {
      setFiles(prev => {
        const next = prev.filter(f => f.id !== id)
        const remaining = next.length ? next : [makeFile({ name: 'Untitled' })]
        if (id === activeId) setActiveId(remaining[0].id)
        return remaining
      })
      return
    }
    setFiles(prev => prev.map(f => (f.id === id ? { ...f, trashed: true, trashedAt: Date.now() } : f)))
  }

  const restoreFile = (id) => setFiles(prev => prev.map(f => (f.id === id ? { ...f, trashed: false, trashedAt: null } : f)))
  // put a deleted entry back where it was, and say where that is
  const restoreWithNote = (f) => {
    restoreFile(f.id)
    const where = folders.find(x => x.id === f.folder)?.name
    setToast(where ? `Restored to ${where}` : 'Restored')
  }
  const askRestore = async (f) => {
    const ok = await askConfirm('Restore this entry?', `\u201c${cardTitleOf(f)}\u201d will go back to your entries.`, { confirmLabel: 'Restore' })
    if (ok) restoreWithNote(f)
  }
  const toggleFavorite = (id) => setFiles(prev => prev.map(f => (f.id === id ? { ...f, favorite: !f.favorite } : f)))

  const toggleSelect = (id) => {
    setSelectedIds(prev => {
      const next = new Set(prev)
      if (next.has(id)) next.delete(id); else next.add(id)
      return next
    })
  }

  const deleteSelected = () => {
    if (isTrashView) {
      setFiles(prev => {
        const next = prev.filter(f => !selectedIds.has(f.id))
        return next.length ? next : [makeFile({ name: 'Untitled' })]
      })
    } else {
      setFiles(prev => prev.map(f => (selectedIds.has(f.id) ? { ...f, trashed: true, trashedAt: Date.now() } : f)))
    }
    setSelectedIds(new Set())
    setSelectionMode(false)
  }

  const restoreSelected = () => {
    const n = selectedIds.size
    setFiles(prev => prev.map(f => (selectedIds.has(f.id) ? { ...f, trashed: false, trashedAt: null } : f)))
    if (n) setToast(n === 1 ? 'Restored' : `${n} entries restored`)
    setSelectedIds(new Set())
    setSelectionMode(false)
  }

  const toggleSelectAllVisible = (visible) => {
    setSelectedIds(prev => {
      const allSelected = visible.length > 0 && visible.every(f => prev.has(f.id))
      const next = new Set(prev)
      if (allSelected) visible.forEach(f => next.delete(f.id))
      else visible.forEach(f => next.add(f.id))
      return next
    })
  }

  const moveSelectedToNewFolder = async () => {
    const name = await askText('New folder', '', { label: 'Folder name', placeholder: 'e.g. Travel', confirmLabel: 'Create & move' })
    if (!name || !name.trim()) return
    const id = `folder-${uid()}`
    setFolders(prev => [...prev, { id, name: name.trim(), color: colorForIndex(prev.length) }])
    setFiles(prev => prev.map(f => (selectedIds.has(f.id) ? { ...f, folder: id } : f)))
    setToast(`Moved ${selectedIds.size} ${selectedIds.size === 1 ? 'entry' : 'entries'} to "${name.trim()}"`)
    setSelectionMoveOpen(false)
    setSelectedIds(new Set())
    setSelectionMode(false)
  }
  const moveSelectedToFolder = (folderId) => {
    setFiles(prev => prev.map(f => (selectedIds.has(f.id) ? { ...f, folder: folderId } : f)))
    const folder = folders.find(fl => fl.id === folderId)
    setToast(`Moved ${selectedIds.size} ${selectedIds.size === 1 ? 'entry' : 'entries'} to "${folder?.name ?? 'folder'}"`)
    setSelectionMoveOpen(false)
    setSelectedIds(new Set())
    setSelectionMode(false)
  }

  const lockSelected = () => {
    const targets = files.filter(f => selectedIds.has(f.id))
    const allLocked = targets.length > 0 && targets.every(f => f.locked)
    setFiles(prev => prev.map(f => (selectedIds.has(f.id) ? { ...f, locked: !allLocked } : f)))
    setToast(allLocked ? 'Unlocked' : 'Locked')
  }

  const shareSelected = async () => {
    const targets = files.filter(f => selectedIds.has(f.id))
    const text = targets
      .map(f => `${f.name || 'Untitled'}\n${f.content.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim()}`)
      .join('\n\n---\n\n')
    if (isNative) {
      shareText(`${targets.length} notes`, text).catch(() => setToast('Could not share these notes'))
    } else if (navigator.share) {
      try { await navigator.share({ title: `${targets.length} notes`, text }) } catch { /* cancelled */ }
    } else {
      try { await navigator.clipboard.writeText(text); setToast('Copied notes to clipboard') }
      catch { setToast('Could not share these notes') }
    }
  }

  const addFolder = async () => {
    const name = await askText('New folder', '', { label: 'Folder name', placeholder: 'e.g. Travel', confirmLabel: 'Create' })
    if (!name || !name.trim()) return false
    const id = `folder-${uid()}`
    setFolders(prev => [...prev, { id, name: name.trim(), color: colorForIndex(prev.length) }])
    setNavFilter(id)
    if (isMobile) setColorFolderId(id) // let them pick a colour for it right away
    return true
  }

  const setFolderColor = (id, color, keepOpen = false) => { setFolders(prev => withFolderColor(prev, id, color)); if (!keepOpen) setColorFolderId(null) }

  const startRenameFolder = (folder) => { setEditingFolderId(folder.id); setEditingFolderName(folder.name) }
  const commitRenameFolder = () => {
    const name = editingFolderName.trim()
    if (name) setFolders(prev => prev.map(f => (f.id === editingFolderId ? { ...f, name } : f)))
    setEditingFolderId(null)
    setEditingFolderName('')
  }

  const deleteFolder = async (folder) => {
    if (folders.length <= 1) return
    const count = files.filter(f => f.folder === folder.id && !f.trashed).length
    const fallbackName = folders[0].id === folder.id ? folders[1].name : folders[0].name
    const ok = await askConfirm(
      `Delete "${folder.name}"?`,
      count ? `${count} note${count === 1 ? '' : 's'} inside will move to "${fallbackName}".` : 'This folder is empty.',
      { confirmLabel: 'Delete', danger: true }
    )
    if (!ok) return
    const remaining = folders.filter(f => f.id !== folder.id)
    const fallback = remaining[0].id
    setFiles(prev => prev.map(f => (f.folder === folder.id ? { ...f, folder: fallback } : f)))
    setFolders(remaining)
    if (navFilter === folder.id) setNavFilter(NAV.ALL)
  }

  const emptyTrash = async () => {
    const n = files.filter(f => f.trashed).length
    if (!n) return
    const ok = await askConfirm('Delete all forever?', `${n === 1 ? 'The entry' : `All ${n} entries`} in Recently deleted will be permanently deleted. This can\u2019t be undone.`, { danger: true, confirmLabel: 'Delete forever' })
    if (!ok) return
    setToast('Deleted forever')
    setFiles(prev => {
      const next = prev.filter(f => !f.trashed)
      return next.length ? next : [makeFile({ name: 'Untitled' })]
    })
    setSelectedIds(new Set())
  }

  const renameFilePrompt = async (file) => {
    const name = await askText('Rename note', file.name, { label: 'Name', confirmLabel: 'Rename' })
    if (name === null) return
    const trimmed = name.trim()
    if (!trimmed) return
    setFiles(prev => prev.map(f => (f.id === file.id && f.name !== trimmed ? { ...f, name: trimmed, updatedAt: Date.now() } : f)))
  }

  // old route: opens the print screen (still used for Print, and as a back-up if a PDF can't be made)
  const printFile = (file) => {
    const html = (
      `<!doctype html><html><head><title>${escapeHtml(file.name || 'Untitled')}</title>` +
      `<style>body{font-family:Georgia,serif;max-width:760px;margin:48px auto;line-height:1.7;color:#1f1f1f;padding:0 24px;}` +
      `h1{font-size:28px;margin-bottom:24px;}</style></head><body>` +
      `<h1>${escapeHtml(file.name || 'Untitled')}</h1>${file.content || '<p></p>'}</body></html>`
    )
    if (isNative) {
      printHtml(file.name || 'Untitled', html).catch(() => setToast("Couldn't open the print screen"))
      return
    }
    const w = window.open('', '_blank')
    if (!w) { setToast('Allow pop-ups to save as PDF'); return }
    w.document.write(html)
    w.document.close()
    w.focus()
    setTimeout(() => w.print(), 300)
  }

  // Save as PDF: makes the file and saves it straight away, no print screen in between
  const exportFileAsPdf = async (file) => {
    const name = file.name || 'Untitled'
    setToast('Making your PDF\u2026')
    try {
      const content = Array.isArray(file.pages) && file.pages.length
        ? file.pages.map(pg => pg.content || '<p>&nbsp;</p>').join('<div style="page-break-before:always"></div>')
        : (file.content || '<p></p>')
      const blob = await htmlToPdf(name, content)
      const filename = `${name.replace(/[\\/:*?"<>|#%]+/g, '-')}.pdf`
      if (isNative) {
        const r = await savePdf(filename, await blobToBase64(blob))
        setToast(r.saved ? `Saved to ${r.where}` : 'PDF ready')
      } else {
        const url = URL.createObjectURL(blob)
        const a = document.createElement('a')
        a.href = url
        a.download = filename
        document.body.appendChild(a)
        a.click()
        a.remove()
        setTimeout(() => URL.revokeObjectURL(url), 10000)
        setToast(`Saved ${filename}`)
      }
    } catch {
      setToast("Couldn't make the PDF - opening the print screen instead")
      printFile(file)
    }
  }
  // Save as Word: builds a real .docx (headings, lists, tables, pictures, colours...) and saves it straight away
  const exportFileAsDocx = async (file, pages) => {
    const name = file.name || 'Untitled'
    setToast('Making your Word file\u2026')
    try {
      const html = pages || (Array.isArray(file.pages) && file.pages.length ? file.pages.map(pg => pg.content) : [file.content || ''])
      const { htmlToDocxBlob } = await import('./docx-export.js')
      const blob = await htmlToDocxBlob(name, html, { orientation: file.orientation, font, author: profileName })
      const filename = `${name.replace(/[\\/:*?"<>|#%]+/g, '-')}.docx`
      if (isNative) {
        const r = await savePdf(filename, await blobToBase64(blob)) // saves any file, despite the name
        setToast(r.saved ? `Saved to ${r.where}` : 'Word file ready')
      } else {
        const url = URL.createObjectURL(blob)
        const a = document.createElement('a')
        a.href = url
        a.download = filename
        document.body.appendChild(a)
        a.click()
        a.remove()
        setTimeout(() => URL.revokeObjectURL(url), 10000)
        setToast(`Saved ${filename}`)
      }
    } catch {
      setToast("Couldn't make a .docx - saving a simpler Word file instead")
      const body = (pages || pagesOf(file).map(pg => pg.content)).join('<br clear="all" style="page-break-before:always">')
      downloadAsWord(name, file.name, body)?.catch(() => setToast("Couldn't export that file"))
    }
  }
  const printDocument = () => {
    if (!isNative) { window.print(); return }
    persistContent()
    const content = pagesOf(active).map(p => p.content || '<p>&nbsp;</p>').join('<div style="page-break-before:always"></div>')
    printFile({ name: active.name, content })
  }
  const exportPdf = () => {
    persistContent()
    const content = pagesOf(active).map(p => p.content || '<p>&nbsp;</p>').join('<div style="page-break-before:always"></div>')
    exportFileAsPdf({ name: active.name, content })
  }
  const exportDocx = () => {
    persistContent()
    exportFileAsDocx(active, collectPagesFromDom(active).map(p => p.content))
  }

  const goHome = () => {
    saveDocument({ leaving: true })
    if (mobileFind) closeFind() // the find bar only belongs to the editor
    setAppView('home')
    setRibbonTab('Home')
    setMobileRibbon(false)
    setMobileMore(false)
    setRibbonPeek(false)
  }
  const pickTab = (tab) => {
    setOpenMenu(null)
    setRibbonTab(tab)
    if (!ribbonCollapsed) return
    if (isMobile) setRibbonCollapsed(false)
    else setRibbonPeek(open => !(open && tab === ribbonTab))
  }
  const goToNav = (filter) => { setNavFilter(filter); setSelectionMode(false); setSelectedIds(new Set()) }

  // Back steps, outermost first; the last one is closed by the next Back.
  useLayoutEffect(() => {
    const backLayers = []
    if (appView === 'editor') {
      backLayers.push(goHome)
      if (readingView) backLayers.push(() => setReadingView(false))
    } else {
      if (isMobile && navFilter !== NAV.ALL) backLayers.push(() => goToNav(NAV.ALL))
      if (isMobile && mobileSeg === 'folders') backLayers.push(() => { setMobileSeg('entries'); setFoldersEditing(false) })
      if (selectionMode) backLayers.push(() => { setSelectionMode(false); setSelectedIds(new Set()); setSelectionMoveOpen(false) })
    }
    if (mobileFind) backLayers.push(closeFind)
    if (mobileRibbon) backLayers.push(() => setMobileRibbon(false))
    if (mobileMore) backLayers.push(() => setMobileMore(false))
    if (ribbonPeek) backLayers.push(() => setRibbonPeek(false))
    if (openMenu) backLayers.push(() => setOpenMenu(null))
    if (kebabOpen) backLayers.push(() => setKebabOpen(false))
    if (gearOpen) backLayers.push(() => setGearOpen(false))
    if (profileMenuOpen) backLayers.push(() => setProfileMenuOpen(false))
    if (photoPickerOpen) backLayers.push(() => setPhotoPickerOpen(false))
    if (selectionMoveOpen) backLayers.push(() => setSelectionMoveOpen(false))
    if (selectionMoreOpen) backLayers.push(() => setSelectionMoreOpen(false))
    if (colorFolderId) backLayers.push(() => setColorFolderId(null))
    if (themeSheetOpen) backLayers.push(() => setThemeSheetOpen(false))
    if (dialog) backLayers.push(() => closeDialog(dialog.kind === 'confirm' ? false : null))
    backLayersRef.current = backLayers
  })

  // what the toolbar may do right now
  const editable = !!active && !active.locked && !readingView
  const canUndo = editable && !!fmt.undo
  const canRedo = editable && !!fmt.redo
  const hasSel = !!fmt.hasSel
  const ribbonTabs = ['File', ...RIBBON_TABS]
  const tabNow = ribbonTabs.includes(ribbonTab) ? ribbonTab : 'Home'
  const onTabKeyDown = (e) => {
    if (!['ArrowRight', 'ArrowLeft', 'Home', 'End'].includes(e.key)) return
    e.preventDefault()
    const i = ribbonTabs.indexOf(tabNow)
    const n = e.key === 'Home' ? 0 : e.key === 'End' ? ribbonTabs.length - 1 : (i + (e.key === 'ArrowRight' ? 1 : -1) + ribbonTabs.length) % ribbonTabs.length
    pickTab(ribbonTabs[n])
    requestAnimationFrame(() => document.getElementById(`ribbon-tab-${ribbonTabs[n]}`)?.focus())
  }
  const toggleMenu = (id) => setOpenMenu(m => (m === id ? null : id))
  const unlockEntry = () => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, locked: false } : f)))
  const setOrientationTo = (o) => { if ((active.orientation === 'landscape' ? 'landscape' : 'portrait') !== o) toggleOrientation() }
  // shown at the start of every editing tab while the entry can't be edited, instead of leaving the buttons silently dead
  const lockNotice = !editable && active ? (
    <div className="ribbon-notice" role="status">
      <LockIcon size={15} />
      <span>{active.locked ? 'This entry is locked, so editing is off.' : 'Reading view is on, so editing is off.'}</span>
      <button className="ribbon-notice-btn" onClick={active.locked ? unlockEntry : () => setReadingView(false)}>{active.locked ? 'Unlock' : 'Back to editing'}</button>
    </div>
  ) : null
  const keepSelection = (e) => { if (e.target.closest?.('button')) e.preventDefault() } // clicking a ribbon button must not drop the text selection
  const copyOrCut = (cmd) => {
    if (!window.getSelection()?.toString()) { setToast('Select some text first'); return }
    let ok
    try { ok = document.execCommand(cmd) } catch { ok = false }
    if (cmd === 'cut') persistContent()
    setToast(ok ? (cmd === 'cut' ? 'Cut' : 'Copied') : "Couldn't reach the clipboard. Use Ctrl+C / Ctrl+X instead.")
  }

  const downloadTxt = () => {
    const text = pageRefs.current.map(el => el?.innerText ?? '').filter(Boolean).join('\n\n')
    if (isNative) {
      shareFile(`${active.name || 'Untitled'}.txt`, text).catch(() => setToast("Couldn't export that file"))
      return
    }
    const blob = new Blob([text], { type: 'text/plain' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `${active.name || 'Untitled'}.txt`
    a.click()
    URL.revokeObjectURL(url)
    setToast('Exported as a text file')
  }

  const triggerImport = () => importInputRef.current?.click()

  const handleImport = async (e) => {
    const file = e.target.files?.[0]
    if (!file) return
    const name = file.name.replace(/\.(txt|md|html|docx)$/i, '') || 'Untitled'
    const folder = isFolderView ? navFilter : (folders[0]?.id ?? DEFAULT_FOLDER)
    let content
    try {
      if (/\.docx$/i.test(file.name)) {
        const buffer = await file.arrayBuffer()
        const result = await mammoth.convertToHtml({ arrayBuffer: buffer })
        content = sanitizeHtml(result.value)
      } else if (/\.html$/i.test(file.name)) {
        content = sanitizeHtml(await file.text())
      } else {
        const raw = await file.text()
        content = raw.split(/\r?\n/).map(line => `<p>${escapeHtml(line)}</p>`).join('')
      }
    } catch {
      setToast("Couldn't read that file")
      e.target.value = ''
      return
    }
    const imported = { ...makeFile({ name, folder, legacy: true }), content, pages: [makePage(content)] }
    setFiles(prev => [imported, ...prev])
    setActiveId(imported.id)
    setAppView('editor')
    setToast(`Imported "${name}"`)
    e.target.value = ''
  }

  const cycleSort = () => setSortMode(m => (m === 'recent' ? 'name' : 'recent'))
  const toggleSortDir = () => setSortDir(d => (d === 'desc' ? 'asc' : 'desc'))

  const nonTrashed = files.filter(f => !f.trashed)
  const allCount = nonTrashed.length
  const favoritesCount = nonTrashed.filter(f => f.favorite).length
  const folderCounts = Object.fromEntries(folders.map(f => [f.id, nonTrashed.filter(n => n.folder === f.id).length]))
  const trashedCount = files.length - nonTrashed.length
  const countLabel = (n) => `${n} ${n === 1 ? 'entry' : 'entries'}`

  let visibleFiles
  if (navFilter === NAV.TRASH) visibleFiles = files.filter(f => f.trashed)
  else if (navFilter === NAV.FAVORITES) visibleFiles = nonTrashed.filter(f => f.favorite)
  else if (navFilter === NAV.OLD) visibleFiles = nonTrashed.filter(f => f.legacy)
  else if (isFolderView) visibleFiles = nonTrashed.filter(f => f.folder === navFilter)
  else visibleFiles = nonTrashed

  const terms = searchTerms(search)
  const searching = terms.length > 0
  // searching looks through every folder (like Samsung Notes), not just the chip that happens to be selected
  const searchingAll = searching && navFilter !== NAV.TRASH && navFilter !== NAV.ALL
  if (searching) {
    if (navFilter !== NAV.TRASH) visibleFiles = nonTrashed
    visibleFiles = visibleFiles.filter(f => fileMatches(f, terms))
  }

  visibleFiles = [...visibleFiles].sort((a, b) => {
    let cmp
    if (sortMode === 'recent') cmp = (isTrashView ? (b.trashedAt ?? b.updatedAt) - (a.trashedAt ?? a.updatedAt) : b.updatedAt - a.updatedAt)
    else cmp = a.name.localeCompare(b.name)
    return sortDir === 'asc' ? -cmp : cmp
  })

  // first entry of each date section (Today, Yesterday, Last month...) gets a header
  const groupStarts = new Map()
  if (sortMode === 'recent') {
    let prevLabel = null
    for (const f of visibleFiles) {
      const label = dateGroupLabel(isTrashView ? (f.trashedAt ?? f.updatedAt) : f.updatedAt)
      if (label !== prevLabel) groupStarts.set(f.id, label)
      prevLabel = label
    }
  }

  const allVisibleSelected = visibleFiles.length > 0 && visibleFiles.every(f => selectedIds.has(f.id))

  const folderName = (id) => folders.find(x => x.id === id)?.name || ''
  const oldCount = nonTrashed.filter(n => n.legacy).length
  const colorFolder = colorFolderId ? folders.find(f => f.id === colorFolderId) : null
  const renameFolderPrompt = async (folder) => {
    const name = await askText('Rename folder', folder.name, { label: 'Folder name', confirmLabel: 'Rename' })
    if (name && name.trim()) setFolders(prev => prev.map(f => (f.id === folder.id ? { ...f, name: name.trim() } : f)))
  }

  // still reading saved notes: show the loading screen (kept after every hook so hooks always run in the same order)
  if (!loaded) {
    return (
      <>
        <Splash key="splash" ready={false} onDone={finishSplash} />
        <style>{APP_CSS}</style>
      </>
    )
  }

  return (
    <>
      <Splash key="splash" ready onDone={finishSplash} />
      <style>{APP_CSS}</style>
      <div className={`shell theme-${theme}${framed ? ' is-framed' : ''}`}>
        <div className="stage">
          <div className={isMobile ? 'device is-mobile' : 'device is-desktop'}>
            <div className={[theme === 'light' ? 'app' : `app ${theme}`, pagesActive ? 'pages-view' : '', wordLayout ? 'word-layout' : ''].filter(Boolean).join(' ')}>
              {appView === 'home' ? (
                <div className="home-layout">
                  <a className="skip-link" href="#home-main" onClick={(e) => { e.preventDefault(); document.getElementById('home-main')?.focus() }}>Skip to entries</a>
                  <aside className={sidebarCollapsed ? 'rail collapsed' : 'rail'}>
                    <div className="rail-scroll">
                      <div className="rail-profile-wrap" ref={profileRef}>
                        <button className="rail-profile" onClick={() => setProfileMenuOpen(o => !o)}>
                          <span className="rail-avatar">{initialsOf(profileName)}</span>
                          <span className="rail-profile-info">
                            <span className="rail-profile-name">{profileName}</span>
                            <span className="rail-profile-sub">Private & offline</span>
                          </span>
                          <span className="rail-profile-caret"><ChevronDown size={14} /></span>
                        </button>
                        <Presence show={profileMenuOpen}>{profileMenuOpen && (
                          <div className="kebab-dropdown rail-profile-dropdown">
                            <button onClick={() => setProfileMenuOpen(false)}>View profile</button>
                            <button onClick={() => setProfileMenuOpen(false)}>Account settings</button>
                            <div className="kebab-divider" />
                            <button onClick={() => setProfileMenuOpen(false)}>Sign out</button>
                          </div>
                        )}</Presence>
                      </div>

                      <nav className="rail-nav">
                        <button className="rail-nav-item theme-toggle" onClick={cycleTheme} title="Switch theme">
                          <span className="rail-nav-icon"><ThemeIcon theme={NEXT_THEME[theme]} /></span>
                          <span className="rail-nav-label">{THEME_META[NEXT_THEME[theme]].label}</span>
                        </button>
                        <button className={navFilter === NAV.ALL ? 'rail-nav-item active' : 'rail-nav-item'} onClick={() => goToNav(NAV.ALL)}>
                          <span className="rail-nav-icon"><FileText size={16} /></span>
                          <span className="rail-nav-label">All entries</span>
                          <span className="rail-nav-count">{allCount}</span>
                        </button>
                        <button className={navFilter === NAV.OLD ? 'rail-nav-item active' : 'rail-nav-item'} onClick={() => goToNav(NAV.OLD)}>
                          <span className="rail-nav-icon"><File size={16} /></span>
                          <span className="rail-nav-label">Old entries</span>
                        </button>
                        <button className={navFilter === NAV.FAVORITES ? 'rail-nav-item active' : 'rail-nav-item'} onClick={() => goToNav(NAV.FAVORITES)}>
                          <span className="rail-nav-icon"><Star size={16} fill={navFilter === NAV.FAVORITES ? 'currentColor' : 'none'} /></span>
                          <span className="rail-nav-label">Favorites</span>
                          <span className="rail-nav-count">{favoritesCount}</span>
                        </button>
                        <button className={navFilter === NAV.TRASH ? 'rail-nav-item active' : 'rail-nav-item'} onClick={() => goToNav(NAV.TRASH)}>
                          <span className="rail-nav-icon"><Trash2 size={16} /></span>
                          <span className="rail-nav-label">Recently deleted</span>
                        </button>
                      </nav>

                      <div className="rail-nav-divider" />

                      <nav className="rail-nav">
                        <div className="rail-nav-item folders-header" role="button" tabIndex={0} aria-expanded={foldersExpanded} onClick={() => setFoldersExpanded(v => !v)} onKeyDown={(e) => { if (e.target === e.currentTarget && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); setFoldersExpanded(v => !v) } }}>
                          <span className="rail-nav-icon">
                            <FolderIcon size={15} />
                          </span>
                          <span className="rail-nav-label">Folders</span>
                          <button className="folder-add-btn" onClick={(e) => { e.stopPropagation(); addFolder() }} title="New folder" aria-label="New folder"><Plus size={12} strokeWidth={2.5} /></button>
                          <span className="rail-nav-caret">{foldersExpanded ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</span>
                        </div>

                        {foldersExpanded && folders.map(folder => (
                          editingFolderId === folder.id ? (
                            <div className="rail-nav-item folder-item folder-item-editing" key={folder.id}>
                              <span className="rail-nav-icon"><FolderIcon size={15} aria-hidden="true" /></span>
                              <input
                                className="folder-rename-input"
                                value={editingFolderName}
                                autoFocus
                                onChange={(e) => setEditingFolderName(e.target.value)}
                                onKeyDown={(e) => { if (e.key === 'Enter') commitRenameFolder(); if (e.key === 'Escape') { setEditingFolderId(null); setEditingFolderName('') } }}
                                onBlur={commitRenameFolder}
                              />
                            </div>
                          ) : (
                            <div key={folder.id} role="button" tabIndex={0} aria-current={navFilter === folder.id ? 'page' : undefined} className={navFilter === folder.id ? 'rail-nav-item folder-item active' : 'rail-nav-item folder-item'} onClick={() => goToNav(folder.id)} onKeyDown={(e) => { if (e.target === e.currentTarget && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); goToNav(folder.id) } }}>
                              <span className="rail-nav-icon" style={{ color: folder.color }}><FolderIcon size={15} aria-hidden="true" /></span>
                              <span className="rail-nav-label">{folder.name}</span>
                              {folderCounts[folder.id] > 0 && <span className="rail-nav-count">{folderCounts[folder.id]}</span>}
                              <span className="folder-row-actions">
                                <button onClick={(e) => { e.stopPropagation(); setColorFolderId(folder.id) }} title="Change folder color" aria-label="Change folder color"><Palette size={12} /></button>
                                <button onClick={(e) => { e.stopPropagation(); startRenameFolder(folder) }} title="Rename folder" aria-label="Rename folder"><Pencil size={12} /></button>
                                {folders.length > 1 && <button onClick={(e) => { e.stopPropagation(); deleteFolder(folder) }} title="Delete folder" aria-label="Delete folder"><Trash2 size={12} /></button>}
                              </span>
                            </div>
                          )
                        ))}
                      </nav>
                    </div>

                    <button
                      className={sidebarCollapsed ? 'rail-edge-toggle collapsed' : 'rail-edge-toggle'}
                      onClick={() => setSidebarCollapsed(c => !c)}
                      title={sidebarCollapsed ? 'Open sidebar' : 'Close sidebar'}
                      aria-label={sidebarCollapsed ? 'Open sidebar' : 'Close sidebar'}
                    >
                      {sidebarCollapsed ? <ChevronRight size={14} /> : <ChevronLeft size={14} />}
                    </button>
                  </aside>

                  <main id="home-main" tabIndex={-1} className={['home-main', mobileSeg === 'folders' ? 'seg-folders' : '', selectionMode ? 'selecting' : ''].filter(Boolean).join(' ')} onTouchStart={(e) => { if (openSwipeRef.current && !e.target.closest('.swipe-wrap')) closeSwipe() }}>
                    <div className="m-top">
                      <h1 className="sr-only">{navLabel(navFilter, folders)}</h1>
                      <div className={mobileSeg === 'folders' || isTrashView ? 'm-tabs on-right' : 'm-tabs'} role="tablist" aria-label="Entries or folders">
                        <button role="tab" aria-selected={mobileSeg === 'entries' && !isTrashView} className={mobileSeg === 'entries' && !isTrashView ? 'm-tab on' : 'm-tab'} onClick={() => { if (isTrashView) goToNav(NAV.ALL); setMobileSeg('entries') }}>Entries</button>
                        <button role="tab" aria-selected={mobileSeg === 'folders' || isTrashView} className={mobileSeg === 'folders' || isTrashView ? 'm-tab on' : 'm-tab'} onClick={() => { setMobileSeg('folders'); setGearOpen(false) }}>Folders</button>
                      </div>
                      <div className="m-gear-wrap" ref={gearRef}>
                        <button className="m-icon-btn" aria-label="Settings and more" aria-haspopup="true" aria-expanded={gearOpen} onClick={() => setGearOpen(o => !o)}><Settings size={19} /></button>
                        <Presence show={gearOpen}>{gearOpen && (
                          <div className="kebab-dropdown m-gear-menu">
                            {mobileSeg !== 'folders' && <button onClick={() => { setSelectionMode(true); setSelectedIds(new Set()); setGearOpen(false) }}><CheckSquare size={16} /> Select entries</button>}
                            <button onClick={() => { triggerImport(); setGearOpen(false) }}><Upload size={16} /> Import file</button>
                            <button onClick={() => { goToNav(NAV.TRASH); setMobileSeg('entries'); setGearOpen(false) }}><RotateCcw size={16} /> Recently deleted{trashedCount ? ` (${trashedCount})` : ''}</button>
                            <div className="kebab-divider" />
                            <button aria-pressed={sortMode === 'recent'} onClick={() => { setSortMode('recent'); setGearOpen(false) }}>Sort by date modified {sortMode === 'recent' && <Check size={15} className="m-menu-check" />}</button>
                            <button aria-pressed={sortMode === 'name'} onClick={() => { setSortMode('name'); setGearOpen(false) }}>Sort by name {sortMode === 'name' && <Check size={15} className="m-menu-check" />}</button>
                            <div className="kebab-divider" />
                            <button className="m-theme-entry" onClick={() => { setGearOpen(false); setThemeSheetOpen(true) }}>
                              <Palette size={16} /> Theme
                              <span className="m-theme-entry-now"><span className="m-theme-dot" style={{ background: THEME_PREVIEW[theme].bg }} />{THEME_PREVIEW[theme].name}<ChevronRight size={15} /></span>
                            </button>
                            <button className="m-theme-entry" onClick={() => { setGearOpen(false); setCatSheetOpen(true) }}><CatIcon size={16} /> Home cat <span className="m-theme-entry-now">{catOn ? CAT_SIZE_NAMES[catSize] : 'Off'}<ChevronRight size={15} /></span></button>
                            <button className="m-theme-entry" onClick={() => { setGearOpen(false); setBuddySheetOpen(true) }}><Smile size={16} /> Writing buddy <span className="m-theme-entry-now">{buddyOn ? BUDDY_SIZE_NAMES[buddySize] : 'Off'}<ChevronRight size={15} /></span></button>
                            {isTrashView && (
                              <>
                                <div className="kebab-divider" />
                                <button className="danger" onClick={() => { setGearOpen(false); emptyTrash() }}><Trash2 size={16} /> Delete all forever</button>
                              </>
                            )}
                          </div>
                        )}</Presence>
                      </div>
                    </div>

                    {isTrashView && (
                      <div className="m-rd-head">
                        <div className="m-rd-top">
                          <button className="m-rd-back" aria-label="Back to folders" onClick={() => { goToNav(NAV.ALL); setMobileSeg('folders') }}><ChevronLeft size={22} /></button>
                          <h2 className="m-rd-title">Recently deleted</h2>
                          {trashedCount > 0 && !selectionMode && <button className="m-pill-btn m-rd-select" onClick={() => { setSelectionMode(true); setSelectedIds(new Set()) }}>Select</button>}
                        </div>
                        <p className="m-rd-note">{`Deleted entries are kept here for ${KEEP_DELETED_DAYS} days, then removed for good. Swipe right or tap one to restore it.`}</p>
                      </div>
                    )}
                    <div className="m-search-row">
                      <div className="search-bar m-search">
                        <span className="search-icon"><SearchIcon size={16} /></span>
                        <input type="search" enterKeyHint="search" autoComplete="off" value={search} onChange={(e) => setSearch(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') e.currentTarget.blur() }} placeholder={isTrashView ? 'Search recently deleted' : 'Search entries'} aria-label="Search entries" />
                        {search && <button className="search-clear" aria-label="Clear search" onClick={() => setSearch('')}><X size={16} /></button>}
                      </div>
                    </div>

                    {!isTrashView && (
                      <div className="m-chips" role="group" aria-label="Filter by folder">
                        <button className={navFilter === NAV.ALL ? 'm-chip on' : 'm-chip'} style={{ '--chip': 'var(--accent)' }} aria-pressed={navFilter === NAV.ALL} onClick={() => { goToNav(NAV.ALL); setMobileSeg('entries') }}>
                          <span className="m-chip-dot" aria-hidden="true" /><span className="m-chip-label">All</span>{allCount > 0 && <span className="m-chip-count">{allCount}</span>}
                        </button>
                        <button className={navFilter === NAV.FAVORITES ? 'm-chip on' : 'm-chip'} style={{ '--chip': 'var(--accent)' }} aria-pressed={navFilter === NAV.FAVORITES} onClick={() => { goToNav(NAV.FAVORITES); setMobileSeg('entries') }}>
                          <Star size={14} fill={navFilter === NAV.FAVORITES ? 'currentColor' : 'none'} aria-hidden="true" /><span className="m-chip-label">Favorites</span>{favoritesCount > 0 && <span className="m-chip-count">{favoritesCount}</span>}
                        </button>
                        {folders.map(folder => (
                          <button key={folder.id} className={navFilter === folder.id ? 'm-chip on' : 'm-chip'} style={{ '--chip': folder.color }} aria-pressed={navFilter === folder.id} onClick={() => { goToNav(folder.id); setMobileSeg('entries') }} onContextMenu={(e) => { e.preventDefault(); setColorFolderId(folder.id) }}>
                            <span className="m-chip-dot" aria-hidden="true" /><span className="m-chip-label">{folder.name}</span>{folderCounts[folder.id] > 0 && <span className="m-chip-count">{folderCounts[folder.id]}</span>}
                          </button>
                        ))}
                        {oldCount > 0 && (
                          <button className={navFilter === NAV.OLD ? 'm-chip on' : 'm-chip'} style={{ '--chip': 'var(--chip-neutral)' }} aria-pressed={navFilter === NAV.OLD} onClick={() => { goToNav(NAV.OLD); setMobileSeg('entries') }}>
                            <span className="m-chip-dot" aria-hidden="true" /><span className="m-chip-label">Old entries</span><span className="m-chip-count">{oldCount}</span>
                          </button>
                        )}
                        <button className="m-chip m-chip-add" onClick={() => { addFolder() }} aria-label="New folder"><Plus size={15} aria-hidden="true" /> New</button>
                      </div>
                    )}

                    <div className="m-folders">
                      <div className="m-folders-head">
                        <h1 className="m-folders-title">Folders</h1>
                        <div className="mf-head-tools">
                          <button className="m-pill-btn" onClick={() => setFoldersEditing(e => !e)} aria-pressed={foldersEditing}>{foldersEditing ? 'Done' : 'Edit'}</button>
                          <button className="m-pill-btn mf-add" onClick={async () => { if (await addFolder()) { setMobileSeg('entries'); setFoldersEditing(false) } }} aria-label="New folder"><Plus size={18} /></button>
                        </div>
                      </div>

                      <div className="mf-quick" role="list" aria-label="Quick views">
                        {[
                          { key: 'all', nav: NAV.ALL, icon: <LayoutGrid size={18} />, name: 'All', count: allCount },
                          { key: 'fav', nav: NAV.FAVORITES, icon: <Star size={18} />, name: 'Favorites', count: favoritesCount },
                          ...(oldCount ? [{ key: 'old', nav: NAV.OLD, icon: <File size={18} />, name: 'Old', count: oldCount }] : []),
                          { key: 'trash', nav: NAV.TRASH, icon: <RotateCcw size={18} />, name: 'Recently deleted', count: trashedCount },
                        ].map(row => (
                          <div key={row.key} role="listitem" className="mf-quick-item">
                            <button className="mf-tile" onClick={() => { goToNav(row.nav); setMobileSeg('entries'); setFoldersEditing(false) }}>
                              <span className="mf-tile-icon" aria-hidden="true">{row.icon}</span>
                              <span className="mf-tile-name">{row.name}</span>
                              <span className="mf-tile-count">{row.count}</span>
                            </button>
                          </div>
                        ))}
                      </div>

                      <h2 className="m-section-label">My folders</h2>
                      <div className="mf-list" role="list" aria-label="My folders">
                        {folders.map(folder => (
                          <div key={folder.id} className="mf-line" role="listitem">
                            <button className="mf-color" style={{ '--chip': folder.color }} aria-label={`Change color of ${folder.name}`} title="Change colour" onClick={() => setColorFolderId(folder.id)}><FolderIcon size={19} /></button>
                            <button
                              className="mf-row"
                              onClick={() => (foldersEditing ? renameFolderPrompt(folder) : (goToNav(folder.id), setMobileSeg('entries')))}
                              aria-label={foldersEditing ? `Rename ${folder.name}` : `${folder.name}, ${countLabel(folderCounts[folder.id] || 0)}`}
                            >
                              <span className="mf-name">{folder.name}</span>
                              <span className="mf-count">{folderCounts[folder.id] || 0}</span>
                              {foldersEditing ? <Pencil size={15} aria-hidden="true" /> : <ChevronRight size={16} className="mf-chevron" aria-hidden="true" />}
                            </button>
                            {foldersEditing && folders.length > 1 && (
                              <button className="mf-del" aria-label={`Delete ${folder.name}`} onClick={() => deleteFolder(folder)}><Trash2 size={16} /></button>
                            )}
                          </div>
                        ))}
                      </div>
                      {foldersEditing && <p className="mf-hint">Tap a name to rename it, the folder icon to change its colour, or the bin to delete it.</p>}
                    </div>

                    {selectionMode ? (
                      <>
                      <div className="selection-topbar" role="toolbar" aria-label="Selected entries">
                        <div className="selection-head">
                          <button className="selection-cancel" aria-label="Cancel selection" onClick={() => { setSelectionMode(false); setSelectedIds(new Set()); setSelectionMoveOpen(false); setSelectionMoreOpen(false) }}>
                            <X size={18} />
                          </button>
                          <span className="selection-count" aria-live="polite">{selectedIds.size ? `${selectedIds.size} selected` : 'Select entries'}</span>
                          <button className={allVisibleSelected ? 'selection-all on' : 'selection-all'} onClick={() => toggleSelectAllVisible(visibleFiles)} disabled={!visibleFiles.length}>
                            {allVisibleSelected ? <CircleCheck size={16} /> : <Circle size={16} />}
                            {allVisibleSelected ? 'Deselect all' : 'Select all'}
                          </button>
                        </div>
                        <div className="selection-topbar-actions">
                          {isTrashView ? (
                            <>
                              <button className="selection-action" onClick={restoreSelected} disabled={!selectedIds.size}><span className="selection-action-icon"><RotateCcw size={14} /></span> Restore</button>
                              <button className="selection-action danger" onClick={deleteSelected} disabled={!selectedIds.size}><span className="selection-action-icon"><Trash2 size={14} /></span> Delete</button>
                            </>
                          ) : (
                            <>
                              <button className="selection-action" disabled={!selectedIds.size} onClick={() => { setSelectionMoreOpen(false); setSelectionMoveOpen(true) }}><span className="selection-action-icon"><FolderInput size={14} /></span> Move</button>
                              <button className="selection-action" disabled={!selectedIds.size} onClick={lockSelected}><span className="selection-action-icon"><LockIcon size={14} /></span> Lock</button>
                              <button className="selection-action" disabled={!selectedIds.size} onClick={shareSelected}><span className="selection-action-icon"><Share2 size={14} /></span> Share</button>
                              {selectedIds.size === 1 && (
                                <button className="selection-action" onClick={() => { setSelectionMoveOpen(false); setSelectionMoreOpen(true) }}><span className="selection-action-icon"><MoreVertical size={14} /></span> More</button>
                              )}
                              <button className="selection-action danger" disabled={!selectedIds.size} onClick={deleteSelected}><span className="selection-action-icon"><Trash2 size={14} /></span> Delete</button>
                            </>
                          )}
                        </div>
                      </div>

                      <Presence show={selectionMoveOpen}>{selectionMoveOpen && (
                        <div className="sheet-scrim" onClick={() => setSelectionMoveOpen(false)}>
                          <div className="sheet" role="dialog" aria-modal="true" aria-label="Move to folder" onClick={(e) => e.stopPropagation()}>
                            <div className="sheet-grab" aria-hidden="true" />
                            <h3 className="sheet-title">Move {selectedIds.size} {selectedIds.size === 1 ? 'entry' : 'entries'} to</h3>
                            <div className="sheet-list">
                              {folders.map(folder => {
                                const picked = files.filter(f => selectedIds.has(f.id))
                                const here = picked.length > 0 && picked.every(f => f.folder === folder.id)
                                return (
                                  <button key={folder.id} className={here ? 'sheet-row here' : 'sheet-row'} style={{ '--pill': folder.color }} onClick={() => moveSelectedToFolder(folder.id)} disabled={here} aria-current={here ? 'true' : undefined}>
                                    <span className="sheet-row-icon"><FolderIcon size={18} /></span>
                                    <span className="sheet-row-name">{folder.name}</span>
                                    {here ? <span className="sheet-row-tag"><Check size={14} /> Here now</span> : <span className="sheet-row-count">{folderCounts[folder.id] || 0}</span>}
                                  </button>
                                )
                              })}
                              <button className="sheet-row new" onClick={moveSelectedToNewFolder}>
                                <span className="sheet-row-icon"><Plus size={18} /></span>
                                <span className="sheet-row-name">New folder</span>
                              </button>
                            </div>
                          </div>
                        </div>
                      )}</Presence>

                      <Presence show={selectionMoreOpen && selectedIds.size === 1}>{selectionMoreOpen && selectedIds.size === 1 && (
                        <div className="sheet-scrim" onClick={() => setSelectionMoreOpen(false)}>
                          <div className="sheet" role="dialog" aria-modal="true" aria-label="More actions" onClick={(e) => e.stopPropagation()}>
                            <div className="sheet-grab" aria-hidden="true" />
                            <h3 className="sheet-title">More actions</h3>
                            <div className="sheet-list">
                              <button className="sheet-row plain" onClick={() => { setSelectionMoreOpen(false); renameFilePrompt(files.find(f => selectedIds.has(f.id))) }}><span className="sheet-row-icon"><Pencil size={18} /></span><span className="sheet-row-name">Rename</span></button>
                              <button className="sheet-row plain" onClick={() => { setSelectionMoreOpen(false); exportFileAsPdf(files.find(f => selectedIds.has(f.id))) }}><span className="sheet-row-icon"><FileDown size={18} /></span><span className="sheet-row-name">Save as PDF</span></button>
                              <button className="sheet-row plain" onClick={() => { setSelectionMoreOpen(false); exportFileAsDocx(files.find(f => selectedIds.has(f.id))) }}><span className="sheet-row-icon"><FileText size={18} /></span><span className="sheet-row-name">Save as Word</span></button>
                            </div>
                          </div>
                        </div>
                      )}</Presence>
                      </>
                    ) : (
                      <div className="home-header">
                        <h1 className="home-title">{navLabel(navFilter, folders)}</h1>
                        <div className="home-header-actions">
                          <button className="topbar-btn" onClick={triggerImport} title="Import a .txt, .md, .html or Word (.docx) file">
                            <span className="topbar-icon"><Upload size={14} /></span> Import File
                          </button>
                          <button className="topbar-btn" onClick={() => { setSelectionMode(true); setSelectedIds(new Set()) }} title="Select notes">
                            <span className="topbar-icon"><CheckSquare size={14} /></span> Select
                          </button>
                          <div className="view-toggle" role="group" aria-label="Layout">
                            <button className={viewMode === 'grid' ? 'on' : ''} aria-pressed={viewMode === 'grid'} onClick={() => setViewMode('grid')} title="Grid view" aria-label="Grid view"><LayoutGrid size={15} /></button>
                            <button className={viewMode === 'list' ? 'on' : ''} aria-pressed={viewMode === 'list'} onClick={() => setViewMode('list')} title="List view" aria-label="List view"><List size={15} /></button>
                          </div>
                          <div className="search-bar">
                            <span className="search-icon"><SearchIcon size={14} /></span>
                            <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search" aria-label="Search notes" />
                          </div>
                          <div className="kebab-wrap" ref={kebabRef}>
                            <button className="kebab-btn" onClick={() => setKebabOpen(o => !o)} aria-label="More options"><MoreVertical size={16} /></button>
                            <Presence show={kebabOpen}>{kebabOpen && (
                              <div className="kebab-dropdown">
                                <button onClick={() => { setSortMode('recent'); setKebabOpen(false) }}>Sort by date modified</button>
                                <button onClick={() => { setSortMode('name'); setKebabOpen(false) }}>Sort by name</button>
                                <button onClick={() => { setViewMode(v => v === 'grid' ? 'list' : 'grid'); setKebabOpen(false) }}>
                                  Switch to {viewMode === 'grid' ? 'list' : 'grid'} view
                                </button>
                                {isTrashView && (
                                  <>
                                    <div className="kebab-divider" />
                                    <button className="danger" onClick={() => { setKebabOpen(false); emptyTrash() }}>Delete all forever</button>
                                  </>
                                )}
                              </div>
                            )}</Presence>
                          </div>
                        </div>
                      </div>
                    )}

                    <div className="home-subrow">
                      <div className="home-subtitle">
                        {countLabel(visibleFiles.length)}
                        {search.trim() ? ` matching \u201c${search.trim()}\u201d${searchingAll ? ' in all folders' : ''}` : ''}
                      </div>
                      <div className="sort-header">
                        <button className="sort-label" onClick={cycleSort} title="Change sort order">{sortMode === 'recent' ? 'Date modified' : 'Name'}</button>
                        <span className="sort-divider">|</span>
                        <button className="sort-dir" onClick={toggleSortDir} title="Toggle sort direction" aria-label="Toggle sort direction">{sortDir === 'desc' ? <ArrowDown size={13} /> : <ArrowUp size={13} />}</button>
                      </div>
                    </div>

                    {visibleFiles.length === 0 ? (
                      <div className="empty-state" role="status">
                        <span className="empty-state-icon" aria-hidden="true">
                          {search.trim() ? <SearchIcon size={24} /> : isTrashView ? <Trash2 size={24} /> : navFilter === NAV.FAVORITES ? <Star size={24} /> : <FileText size={24} />}
                        </span>
                        <p className="empty-state-title">
                          {search.trim() ? 'No matches' : isTrashView ? 'Nothing deleted recently' : navFilter === NAV.OLD ? 'No old entries' : navFilter === NAV.FAVORITES ? 'No favorites yet' : 'No entries here yet'}
                        </p>
                        <p className="empty-state-hint">
                          {search.trim() ? 'Try a different word or clear the search.' : isTrashView ? `Entries you delete stay here for ${KEEP_DELETED_DAYS} days, so you can get them back.` : navFilter === NAV.OLD ? 'Entries from older versions will appear here.' : navFilter === NAV.FAVORITES ? 'Tap the star on an entry to keep it here.' : 'Start your first entry. It only takes a moment.'}
                        </p>
                        {!search.trim() && !isTrashView && navFilter !== NAV.OLD && navFilter !== NAV.FAVORITES && (
                          <button className="empty-cta" onClick={addFile}><Plus size={16} /> Write an entry</button>
                        )}
                      </div>
                    ) : (
                      <div key={String(navFilter)} className={viewMode === 'list' ? 'card-grid list' : 'card-grid'}>
                        {visibleFiles.map(f => {
                          const selected = selectedIds.has(f.id)
                          const groupLabel = groupStarts.get(f.id)
                          const showGroup = !!groupLabel
                          return (
                            <Fragment key={f.id}>
                            {showGroup && <div className="date-group-header" role="heading" aria-level={3}>{groupLabel}</div>}
                            <div className="swipe-wrap">
                            {!selectionMode && (
                              <>
                                {isTrashView ? (
                                  <button className="swipe-act swipe-fav swipe-restore" tabIndex={-1} aria-hidden="true" onClick={(e) => swipeRestore(f, e.currentTarget.parentElement.querySelector('.note-card'))}>
                                    <RotateCcw size={20} /><span className="swipe-idle">Restore</span><span className="swipe-armed">Release to restore</span>
                                  </button>
                                ) : (
                                  <button className="swipe-act swipe-fav" tabIndex={-1} aria-hidden="true" onClick={() => { toggleFavorite(f.id); closeSwipe() }}>
                                    <Star size={20} fill={f.favorite ? 'currentColor' : 'none'} /><span className="swipe-idle">{f.favorite ? 'Unstar' : 'Star'}</span><span className="swipe-armed">{f.favorite ? 'Release to unstar' : 'Release to star'}</span>
                                  </button>
                                )}
                                <button className="swipe-act swipe-del" tabIndex={-1} aria-hidden="true" onClick={(e) => swipeDelete(f, e.currentTarget.parentElement.querySelector('.note-card'))}>
                                  <Trash2 size={20} /><span className="swipe-idle">{isTrashView ? 'Delete forever' : 'Delete'}</span><span className="swipe-armed">{isTrashView ? 'Release to delete forever' : 'Release to delete'}</span>
                                </button>
                              </>
                            )}
                            <div
                              className={selected ? 'note-card selected' : 'note-card'}
                              style={{ '--note-accent': colorForId(f.id) }}
                              onTouchStart={(e) => { onSwipeStart(e, f.id); startPress(e, f) }}
                              onTouchMove={(e) => { onSwipeMove(e); movePress(e) }}
                              onTouchEnd={() => { cancelPress(); onSwipeEnd(f) }}
                              onTouchCancel={(e) => {
                                cancelPress()
                                if (!swipeRef.current?.active) { swipeRef.current = null; return }
                                swipeRef.current = null
                                openSwipeRef.current = null
                                e.currentTarget.style.transition = ''
                                e.currentTarget.style.translate = ''
                                delete e.currentTarget.parentElement.dataset.armed
                                releaseDir(e.currentTarget)
                              }}
                              onMouseDown={(e) => { if (e.button === 0 && !('ontouchstart' in window)) startPress(e, f) }}
                              onMouseMove={movePress}
                              onMouseUp={cancelPress}
                              onMouseLeave={cancelPress}
                              onContextMenu={(e) => {
                                e.preventDefault()
                                if (!selectionMode && Date.now() - lastLongPress.current > 700) {
                                  cancelPress()
                                  lastLongPress.current = Date.now()
                                  setSelectionMode(true)
                                  setSelectedIds(new Set([f.id]))
                                }
                              }}
                              onClick={() => {
                                if (Date.now() - lastLongPress.current < 700) return
                                if (Date.now() - lastSwipeAt.current < 350) return
                                if (openSwipeRef.current) { closeSwipe(); return }
                                if (selectionMode) toggleSelect(f.id)
                                else if (isTrashView) askRestore(f)
                                else openFile(f.id)
                              }}
                            >
                              {selectionMode && <span className={selected ? 'select-check on' : 'select-check'}>{selected && <Check size={12} strokeWidth={3} />}</span>}
                              {!selectionMode && !isTrashView && (
                                <button className={f.favorite ? 'note-card-star on' : 'note-card-star'} onClick={(e) => { e.stopPropagation(); toggleFavorite(f.id) }} title={f.favorite ? 'Unfavorite' : 'Favorite'} aria-label={`Favorite ${f.name || 'Untitled'}`} aria-pressed={!!f.favorite}>
                                  <Star size={13} fill={f.favorite ? 'currentColor' : 'none'} />
                                </button>
                              )}
                              {!selectionMode && isTrashView && (
                                <button className="note-card-restore" onClick={(e) => { e.stopPropagation(); restoreWithNote(f) }} title="Restore" aria-label={`Restore ${cardTitleOf(f)}`}><RotateCcw size={13} /><span className="m-restore-label">Restore</span></button>
                              )}
                              <div className="note-card-thumb">
                                <span className="note-card-snippet">{searching ? highlightNodes(excerptOf(f, terms), terms) : (snippetOf(allHtml(f)) || 'A blank page, waiting...')}</span>
                              </div>
                              <button className="note-card-caption note-card-open" aria-pressed={selectionMode ? selected : undefined}>
                                {searching ? highlightNodes(cardTitleOf(f), terms) : cardTitleOf(f)}
                                {f.locked && <span className="caption-lock" aria-label="Locked"><LockIcon size={10} /></span>}
                                {f.favorite && !isTrashView && <span className="caption-star" aria-label="Favorite"><Star size={10} fill="currentColor" /></span>}
                              </button>
                              {!searching && cardPreviewOf(f) && <span className="m-card-preview">{cardPreviewOf(f)}</span>}
                              <span className="m-card-sub">{f.trashed ? daysLeftLabel(f) : [folderName(f.folder), formatDate(f.updatedAt)].filter(Boolean).join(' \u00b7 ')}</span>
                              {searching && bodyHit(f, terms) && <span className="m-card-hit">{highlightNodes(excerptOf(f, terms), terms)}</span>}
                              <span className="note-card-date">{formatDate(f.trashed ? (f.trashedAt ?? f.updatedAt) : f.updatedAt)}</span>
                              {!selectionMode && !isTrashView && (
                                <button className="note-card-select" onClick={(e) => { e.stopPropagation(); setSelectionMode(true); setSelectedIds(new Set([f.id])) }} title="Select" aria-label={`Select ${f.name || 'Untitled'}`}>
                                  <span className="note-card-select-dot" />
                                </button>
                              )}
                              {!selectionMode && isTrashView && (
                                <button className="note-card-delete" onClick={async (e) => { e.stopPropagation(); if (await askConfirm('Delete forever?', `\u201c${cardTitleOf(f)}\u201d will be permanently deleted. This can\u2019t be undone.`, { danger: true, confirmLabel: 'Delete forever' })) { deleteFile(f.id); setToast('Deleted forever') } }} title="Delete forever" aria-label={`Delete ${cardTitleOf(f)} forever`}><X size={13} /></button>
                              )}
                            </div>
                            </div>
                            </Fragment>
                          )
                        })}
                      </div>
                    )}

                    {!isTrashView && !selectionMode && (
                      <button className="fab-new-note" onClick={addFile} title="Write a new entry">
                        <span className="fab-icon"><FilePlus size={16} /></span>
                        <span className="fab-label">New entry</span>
                      </button>
                    )}

                    {toast && <div className="toast" role="status" aria-live="polite">{toast}</div>}
                    {undo && !toast && (
                      <div className="toast undo-toast" role="status" aria-live="polite">
                        <span><strong>“{undo.name}” deleted</strong><small>{`It\u2019s in Recently deleted for ${KEEP_DELETED_DAYS} days.`}</small></span>
                        <button onClick={() => { restoreFile(undo.id); setUndo(null); setToast('Restored') }}>Undo</button>
                      </div>
                    )}
                  </main>

                </div>
              ) : !active ? (
                <div className="editor-layout">
                  <div className="word-topbar">
                    <button className="word-return-btn" onClick={goHome}><ArrowLeft size={14} /> Return</button>
                  </div>
                  <p className="empty-state">No document open.</p>
                </div>
              ) : (
                <div className="editor-layout">
                  <div className="m-word-bar">
                    <div className="m-word-row">
                      <button className="m-word-btn" onClick={goHome} aria-label="Done, save and return"><Check size={24} /></button>
                      {active.locked && <LockIcon size={15} className="m-word-lock" aria-label="Locked" />}
                      <input
                        className="m-word-title"
                        value={active.name === 'Untitled' && !titleTyped ? '' : active.name}
                        onChange={(e) => { setTitleTyped(true); renameActive(e.target.value) }}
                        onFocus={() => { setMobileMore(false); setMobileRibbon(false) }}
                        onBlur={() => setTitleTyped(false)}
                        onKeyDown={(e) => { if (e.key === 'Enter' && !e.nativeEvent.isComposing) { e.preventDefault(); focusBodyStart() } }}
                        placeholder="Title"
                        aria-label="Document title"
                        enterKeyHint="next"
                        disabled={active.locked || readingView}
                      />
                      <button className="m-word-btn" onClick={() => { setMobileMore(false); setMobileRibbon(false); setThemeSheetOpen(true) }} aria-label="Change theme" title="Change theme"><Palette size={21} /></button>
                      <button className="m-word-btn" onClick={() => { setMobileMore(false); setMobileRibbon(false); openFind(false) }} aria-label="Find in entry" title="Find in entry"><SearchIcon size={21} /></button>
                      <div className="m-word-more-wrap">
                        <button className="m-word-btn" onClick={() => { setMobileMore(o => !o); setMobileRibbon(false) }} aria-label="More" aria-haspopup="true" aria-expanded={mobileMore}><MoreVertical size={21} /></button>
                        <Presence show={mobileMore}>{mobileMore && (
                          <div className="m-word-menu" role="menu">
                            <div className="m-menu-sec">Find</div>
                            <button role="menuitem" onClick={() => { setMobileMore(false); openFind(false) }}><SearchIcon size={17} /> Find in entry</button>
                            <button role="menuitem" onClick={() => { openFind(true) }}><ArrowLeftRight size={17} /> Find and replace</button>
                            <button role="menuitem" onClick={() => { setToast(`${wordCount(allHtml(active))} words \u00b7 ${charCount(allHtml(active))} characters`); setMobileMore(false) }}><Hash size={17} /> Word count</button>

                            <div className="m-menu-sec">View</div>
                            <button role="menuitemcheckbox" aria-checked={readingView} onClick={() => { setReadingView(r => !r); setMobileMore(false) }}><BookOpen size={17} /> Reading view <span className="m-menu-state">{readingView ? 'On' : 'Off'}</span></button>
                            <button role="menuitemcheckbox" aria-checked={pagesView} onClick={() => { setPagesView(v => !v); setMobileMore(false) }}>{pagesView ? <FileText size={17} /> : <Smartphone size={17} />} Page layout <span className="m-menu-state">{pagesView ? 'On' : 'Off'}</span></button>
                            <button role="menuitem" className="m-theme-entry" onClick={() => { setMobileMore(false); setBuddySheetOpen(true) }}><Smile size={17} /> Writing buddy <span className="m-theme-entry-now">{buddyOn ? BUDDY_SIZE_NAMES[buddySize] : 'Off'}<ChevronRight size={15} /></span></button>
                            {!pagesActive && (
                              <div className="m-word-menu-zoom" role="group" aria-label="Zoom">
                                <span><ZoomIn size={17} /> Zoom</span>
                                <div>
                                  <button onClick={() => changeZoom(z => z - 10)} disabled={zoom <= 50} aria-label="Zoom out"><Minus size={16} /></button>
                                  <button className="zoom-reset" onClick={() => changeZoom(100)} aria-label="Reset zoom to 100 percent">{zoom}%</button>
                                  <button onClick={() => changeZoom(z => z + 10)} disabled={zoom >= 200} aria-label="Zoom in"><Plus size={16} /></button>
                                </div>
                              </div>
                            )}

                            <button role="menuitem" className="m-theme-entry" onClick={() => { setMobileMore(false); setThemeSheetOpen(true) }}>
                              <Palette size={17} /> Theme
                              <span className="m-theme-entry-now"><span className="m-theme-dot" style={{ background: THEME_PREVIEW[theme].bg }} />{THEME_PREVIEW[theme].name}<ChevronRight size={15} /></span>
                            </button>

                            <div className="m-menu-sec">Review</div>
                            <button role="menuitemcheckbox" aria-checked={spellCheckOn} onClick={() => { setSpellCheckOn(v => !v); setToast(spellCheckOn ? 'Spell check off' : 'Spell check on'); setMobileMore(false) }}><SpellCheck size={17} /> Spell check <span className="m-menu-state">{spellCheckOn ? 'On' : 'Off'}</span></button>
                            {editable && <button role="menuitem" onClick={() => { setMobileMore(false); insertComment() }}><MessageSquarePlus size={17} /> Add comment</button>}

                            <div className="m-menu-sec">Entry</div>
                            <button role="menuitem" onClick={() => { saveDocument(); setMobileMore(false) }}><Save size={17} /> Save</button>
                            <button role="menuitem" onClick={() => { addPage(); setMobileMore(false) }}><FilePlus2 size={17} /> New page</button>
                            {activePages.length > 1 && !active.locked && (
                              <button role="menuitem" className="danger" onClick={() => { setMobileMore(false); deletePage(activePageIndex) }}><Trash2 size={17} /> Delete page {activePageIndex + 1}</button>
                            )}
                            <button role="menuitem" onClick={() => { triggerImport(); setMobileMore(false) }}><Upload size={17} /> Import file</button>

                            <div className="m-menu-sec">Share</div>
                            <button role="menuitem" onClick={() => { exportPdf(); setMobileMore(false) }}><FileDown size={17} /> Save as PDF</button>
                            <button role="menuitem" onClick={() => { printDocument(); setMobileMore(false) }}><Printer size={17} /> Print</button>
                            <button role="menuitem" onClick={() => { downloadTxt(); setMobileMore(false) }}><Download size={17} /> Export as text</button>
                            <button role="menuitem" onClick={() => { exportDocx(); setMobileMore(false) }}><Download size={17} /> Export as Word</button>
                          </div>
                        )}</Presence>
                      </div>
                    </div>
                  </div>
                  <div className="word-topbar">
                    <div className="word-topbar-left">
                      <button className="word-return-btn" onClick={goHome} title="Save and go back to all notes"><ArrowLeft size={14} /> Notes</button>
                      <span className="word-topbar-divider" />
                      <div className="qat" role="toolbar" aria-label="Quick access">
                        <button className="word-icon-btn" onMouseDown={(e) => e.preventDefault()} onClick={saveDocument} title="Save (Ctrl+S)" aria-label="Save"><Save size={15} /></button>
                        <button className="word-icon-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => exec('undo')} disabled={!canUndo} title="Undo (Ctrl+Z)" aria-label="Undo"><Undo2 size={15} /></button>
                        <button className="word-icon-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => exec('redo')} disabled={!canRedo} title="Redo (Ctrl+Y)" aria-label="Redo"><Redo2 size={15} /></button>
                      </div>
                    </div>
                    <div className="word-topbar-title">
                      <span className="word-topbar-name">{active.name || 'Untitled'}</span>
                      {active.locked && (
                        <button className="menubar-lock-badge" onClick={unlockEntry} title="This entry is locked. Click to unlock.">
                          <LockIcon size={11} /> Locked
                        </button>
                      )}
                      <span className={saveState === 'saved' ? 'word-topbar-status saved' : 'word-topbar-status'} role="status">
                        {saveState === 'saved' ? <CircleCheck size={12} /> : <CircleDot size={12} />}
                        {saveState === 'saved' ? 'All changes saved' : 'Saving…'}
                      </span>
                    </div>
                    <div className="word-topbar-right">
                      <span className="word-topbar-user">
                        <span className="word-topbar-avatar">{initialsOf(profileName)}</span>
                        {profileName}
                      </span>
                      <RibbonMenu open={openMenu === 'export'} onToggle={() => toggleMenu('export')} triggerClass="word-share-btn" title="Export or print" align="right"
                        trigger={<><Download size={13} /> Export <ChevronDown size={12} /></>}>
                        <button className="ribbon-pop-item" role="menuitem" onClick={() => { setOpenMenu(null); exportDocx() }}><Download size={14} /> Word document (.docx)</button>
                        <button className="ribbon-pop-item" role="menuitem" onClick={() => { setOpenMenu(null); downloadTxt() }}><FileText size={14} /> Plain text (.txt)</button>
                        <button className="ribbon-pop-item" role="menuitem" onClick={() => { setOpenMenu(null); exportPdf() }}><FileDown size={14} /> Save as PDF</button>
                        <button className="ribbon-pop-item" role="menuitem" onClick={() => { setOpenMenu(null); printDocument() }}><Printer size={14} /> Print</button>
                      </RibbonMenu>
                    </div>
                  </div>

                  {!isMobile && (
                  <div className={mobileRibbon ? 'word-ribbon m-open' : ribbonPeek ? 'word-ribbon peek' : 'word-ribbon'}>
                    <div className="word-ribbon-tabs" role="tablist" aria-label="Ribbon tabs" onKeyDown={onTabKeyDown}>
                      {ribbonTabs.map(tab => (
                        <button
                          key={tab}
                          id={`ribbon-tab-${tab}`}
                          className={(tab === 'File' ? 'word-ribbon-tab word-ribbon-tab-file' : 'word-ribbon-tab') + (tabNow === tab ? ' active' : '')}
                          role="tab"
                          aria-selected={tabNow === tab}
                          aria-controls="ribbon-panel"
                          tabIndex={tabNow === tab ? 0 : -1}
                          onClick={() => pickTab(tab)}
                          onDoubleClick={() => { setRibbonCollapsed(c => !c); setRibbonPeek(false) }}
                        >
                          {tab}
                        </button>
                      ))}
                      <button
                        className="ribbon-collapse-toggle"
                        onClick={() => { if (isMobile) setMobileRibbon(false); else { setRibbonCollapsed(c => !c); setRibbonPeek(false) } }}
                        title={isMobile ? 'Close the ribbon' : ribbonCollapsed ? 'Keep the ribbon open' : 'Collapse the ribbon (double-click a tab to bring it back)'}
                        aria-label={isMobile ? 'Close the ribbon' : ribbonCollapsed ? 'Keep the ribbon open' : 'Collapse the ribbon'}
                      >
                        {isMobile || !ribbonCollapsed ? (isMobile ? <ChevronDown size={16} /> : <ChevronUp size={14} />) : <ChevronDown size={14} />}
                      </button>
                    </div>

                    {(!ribbonCollapsed || ribbonPeek) && (
                      <div key={tabNow} className="word-ribbon-body" id="ribbon-panel" role="tabpanel" aria-labelledby={`ribbon-tab-${tabNow}`} onMouseDown={keepSelection}>
                        {tabNow === 'File' && (
                          <>
                            <div className="ribbon-group">
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={saveDocument} title="Save (Ctrl+S)"><Save size={22} />Save</button>
                                <button className="ribbon-btn ribbon-tile" onClick={addFile} title="Start a new document"><FilePlus2 size={22} />New</button>
                                <button className="ribbon-btn ribbon-tile" onClick={triggerImport} title="Open a Word, text or HTML file"><Upload size={22} />Import</button>
                                <button className="ribbon-btn ribbon-tile" onClick={goHome} title="Save and go back to all notes"><ArrowLeft size={22} />All notes</button>
                              </div>
                              <div className="ribbon-group-label">Document</div>
                            </div>
                            <div className="ribbon-group">
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={exportDocx} title="Save a copy as a Word document"><Download size={22} />Word</button>
                                <button className="ribbon-btn ribbon-tile" onClick={downloadTxt} title="Save a copy as plain text"><FileText size={22} />Text</button>
                                <button className="ribbon-btn ribbon-tile" onClick={printDocument} title="Print or save as PDF"><Printer size={22} />Print</button>
                              </div>
                              <div className="ribbon-group-label">Export</div>
                            </div>
                            <div className="ribbon-group">
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <label className="ribbon-field">
                                  <span><FolderInput size={13} /> Folder</span>
                                  <select className="ribbon-select" aria-label="Move to folder" value={active.folder} onChange={(e) => setFiles(prev => prev.map(f => (f.id === activeId ? { ...f, folder: e.target.value } : f)))}>
                                    {folders.map(f => <option key={f.id} value={f.id}>{f.name}</option>)}
                                  </select>
                                </label>
                              </div>
                              <div className="ribbon-group-label">Organize</div>
                            </div>
                            <div className="ribbon-group">
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={showKeyboardShortcuts}><Keyboard size={22} />Shortcuts</button>
                                <button className="ribbon-btn ribbon-tile" onClick={showAbout}><Info size={22} />About</button>
                              </div>
                              <div className="ribbon-group-label">Help</div>
                            </div>
                          </>
                        )}

                        {tabNow === 'Home' && (
                          <>
                            {lockNotice}
                            <div className="ribbon-group">
                              <div className="ribbon-group-content ribbon-clipboard">
                                <button className="ribbon-btn ribbon-tile" onClick={pasteFromClipboard} disabled={!editable} title="Paste (Ctrl+V)"><Clipboard size={22} />Paste</button>
                                <div className="ribbon-clipboard-mini">
                                  <button className="ribbon-btn ribbon-btn-row" onClick={() => copyOrCut('cut')} disabled={!editable || !hasSel} title="Cut (Ctrl+X)"><Scissors size={13} />Cut</button>
                                  <button className="ribbon-btn ribbon-btn-row" onClick={() => copyOrCut('copy')} disabled={!hasSel} title="Copy (Ctrl+C)"><Copy size={13} />Copy</button>
                                </div>
                              </div>
                              <div className="ribbon-group-label">Clipboard</div>
                            </div>

                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <div className="ribbon-row">
                                  <select className="ribbon-select ribbon-select-font" aria-label="Font" value={fmt.fontName || font} onChange={(e) => { setFont(e.target.value); exec('fontName', e.target.value) }}>
                                    {FONTS.map(f => <option key={f} value={f}>{f.split(',')[0].replace(/"/g, '')}</option>)}
                                  </select>
                                  <select className="ribbon-select ribbon-select-narrow" aria-label="Font size" onChange={(e) => exec('fontSize', e.target.value)} value={fmt.fontSize || '3'}>
                                    {SIZES.map(s => <option key={s.value} value={s.value}>{s.label}</option>)}
                                  </select>
                                  <button className="ribbon-btn" onClick={() => stepFontSize(1)} title="Bigger text" aria-label="Bigger text"><span className="font-step">A<Plus size={9} strokeWidth={3} /></span></button>
                                  <button className="ribbon-btn" onClick={() => stepFontSize(-1)} title="Smaller text" aria-label="Smaller text"><span className="font-step">A<Minus size={9} strokeWidth={3} /></span></button>
                                </div>
                                <div className="ribbon-row">
                                  <button className={fmt.bold ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.bold} onClick={() => exec('bold')} title="Bold (Ctrl+B)"><Bold size={15} /></button>
                                  <button className={fmt.italic ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.italic} onClick={() => exec('italic')} title="Italic (Ctrl+I)"><Italic size={15} /></button>
                                  <button className={fmt.underline ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.underline} onClick={() => exec('underline')} title="Underline (Ctrl+U)"><Underline size={15} /></button>
                                  <button className={fmt.strike ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.strike} onClick={() => exec('strikeThrough')} title="Strikethrough"><Strikethrough size={15} /></button>
                                  <span className="ribbon-sep" />
                                  <span className="ribbon-split">
                                    <button className="ribbon-btn ribbon-split-main" onClick={() => exec('foreColor', fgColor)} title="Text colour" aria-label="Text colour">
                                      <span className="ribbon-color-icon"><Baseline size={15} /><span className="ribbon-swatch" style={{ background: fgColor }} /></span>
                                    </button>
                                    <RibbonMenu open={openMenu === 'fg'} onToggle={() => toggleMenu('fg')} triggerClass="ribbon-btn ribbon-split-caret" title="Choose a text colour" trigger={<ChevronDown size={11} />}>
                                      <div className="ribbon-pop-title">Text colour</div>
                                      <div className="ribbon-pop-palette">
                                        {TEXT_COLORS.map(c => <button key={c} className={fgColor === c ? 'color-chip on' : 'color-chip'} style={{ background: c }} title={c} aria-label={c} onClick={() => { setFgColor(c); exec('foreColor', c); setOpenMenu(null) }} />)}
                                      </div>
                                      <label className="ribbon-pop-item ribbon-pop-custom">Custom colour…<input type="color" value={fgColor} onChange={(e) => { setFgColor(e.target.value); exec('foreColor', e.target.value) }} /></label>
                                    </RibbonMenu>
                                  </span>
                                  <span className="ribbon-split">
                                    <button className="ribbon-btn ribbon-split-main" onClick={() => exec('hiliteColor', hlColor)} title="Highlight" aria-label="Highlight">
                                      <span className="ribbon-color-icon"><Highlighter size={15} /><span className="ribbon-swatch" style={{ background: hlColor }} /></span>
                                    </button>
                                    <RibbonMenu open={openMenu === 'hl'} onToggle={() => toggleMenu('hl')} triggerClass="ribbon-btn ribbon-split-caret" title="Choose a highlight colour" trigger={<ChevronDown size={11} />}>
                                      <div className="ribbon-pop-title">Highlight</div>
                                      <div className="ribbon-pop-palette">
                                        {HIGHLIGHTS.map(c => <button key={c} className={hlColor === c ? 'color-chip on' : 'color-chip'} style={{ background: c }} title={c} aria-label={c} onClick={() => { setHlColor(c); exec('hiliteColor', c); setOpenMenu(null) }} />)}
                                      </div>
                                      <button className="ribbon-pop-item" role="menuitem" onClick={() => { exec('hiliteColor', 'transparent'); setOpenMenu(null) }}><Eraser size={14} /> Remove highlight</button>
                                      <label className="ribbon-pop-item ribbon-pop-custom">Custom colour…<input type="color" value={hlColor} onChange={(e) => { setHlColor(e.target.value); exec('hiliteColor', e.target.value) }} /></label>
                                    </RibbonMenu>
                                  </span>
                                  <RibbonMenu open={openMenu === 'more-text'} onToggle={() => toggleMenu('more-text')} triggerClass="ribbon-btn" title="More text options" trigger={<><CaseSensitive size={16} /><ChevronDown size={11} /></>}>
                                    <button className={fmt.sub ? 'ribbon-pop-item on' : 'ribbon-pop-item'} role="menuitemcheckbox" aria-checked={!!fmt.sub} onClick={() => { exec('subscript'); setOpenMenu(null) }}><Subscript size={14} /> Subscript</button>
                                    <button className={fmt.sup ? 'ribbon-pop-item on' : 'ribbon-pop-item'} role="menuitemcheckbox" aria-checked={!!fmt.sup} onClick={() => { exec('superscript'); setOpenMenu(null) }}><Superscript size={14} /> Superscript</button>
                                    <button className="ribbon-pop-item" role="menuitem" disabled={!hasSel} onClick={() => { changeCase(); setOpenMenu(null) }}><CaseSensitive size={14} /> Change case</button>
                                    <button className="ribbon-pop-item" role="menuitem" onClick={() => { exec('removeFormat'); setToast('Formatting cleared'); setOpenMenu(null) }}><Eraser size={14} /> Clear formatting</button>
                                  </RibbonMenu>
                                </div>
                              </div>
                              <div className="ribbon-group-label">Font</div>
                            </div>

                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <div className="ribbon-row">
                                  <button className={fmt.ul ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.ul} onClick={() => exec('insertUnorderedList')} title="Bulleted list"><List size={15} /></button>
                                  <button className={fmt.ol ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.ol} onClick={() => exec('insertOrderedList')} title="Numbered list"><ListOrdered size={15} /></button>
                                  <span className="ribbon-sep" />
                                  <button className="ribbon-btn" onClick={() => exec('outdent')} title="Decrease indent"><IndentDecrease size={15} /></button>
                                  <button className="ribbon-btn" onClick={() => exec('indent')} title="Increase indent"><IndentIncrease size={15} /></button>
                                </div>
                                <div className="ribbon-row">
                                  <button className={fmt.justifyLeft ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.justifyLeft} onClick={() => exec('justifyLeft')} title="Align left"><AlignLeft size={15} /></button>
                                  <button className={fmt.justifyCenter ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.justifyCenter} onClick={() => exec('justifyCenter')} title="Center"><AlignCenter size={15} /></button>
                                  <button className={fmt.justifyRight ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.justifyRight} onClick={() => exec('justifyRight')} title="Align right"><AlignRight size={15} /></button>
                                  <button className={fmt.justifyFull ? 'ribbon-btn on' : 'ribbon-btn'} aria-pressed={!!fmt.justifyFull} onClick={() => exec('justifyFull')} title="Justify"><AlignJustify size={15} /></button>
                                </div>
                              </div>
                              <div className="ribbon-group-label">Paragraph</div>
                            </div>

                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content ribbon-styles">
                                {STYLE_PRESETS.map(preset => (
                                  <button key={preset.id} className={(fmt.block || 'p') === preset.block && preset.id !== 'nospacing' ? 'style-swatch on' : 'style-swatch'} aria-pressed={(fmt.block || 'p') === preset.block && preset.id !== 'nospacing'} onClick={() => applyStyle(preset)} title={`Apply ${preset.label}`}>
                                    <span className="style-swatch-preview">{preset.preview}</span>
                                    <span className="style-swatch-label">{preset.label}</span>
                                  </button>
                                ))}
                              </div>
                              <div className="ribbon-group-label">Styles</div>
                            </div>

                            <div className="ribbon-group">
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <button className="ribbon-btn ribbon-btn-row" onClick={() => openFind(false)} title="Find (Ctrl+F)"><SearchIcon size={13} />Find</button>
                                <button className="ribbon-btn ribbon-btn-row" onClick={() => openFind(true)} title="Replace (Ctrl+H)"><ArrowLeftRight size={13} />Replace</button>
                                <button className="ribbon-btn ribbon-btn-row" onClick={() => exec('selectAll')} disabled={!editable} title="Select all (Ctrl+A)"><MousePointer2 size={13} />Select all</button>
                              </div>
                              <div className="ribbon-group-label">Editing</div>
                            </div>
                          </>
                        )}

                        {tabNow === 'Insert' && (
                          <>
                            {lockNotice}
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={addPage} title="Add a page at the end"><FilePlus2 size={22} />New page</button>
                                <button className="ribbon-btn ribbon-tile" onClick={() => deletePage(activePageIndex)} disabled={activePages.length <= 1} title={`Delete page ${activePageIndex + 1}`}><Trash2 size={22} />Delete page</button>
                              </div>
                              <div className="ribbon-group-label">Pages</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={insertPicture} title="Insert a picture"><ImageIcon size={22} />Picture</button>
                                <button className="ribbon-btn ribbon-tile" onClick={insertTable} title="Insert a table"><Table size={22} />Table</button>
                                <button className="ribbon-btn ribbon-tile" onClick={insertDivider} title="Insert a divider line"><Minus size={22} />Divider</button>
                              </div>
                              <div className="ribbon-group-label">Illustrations</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={insertLink} title="Insert a link"><Link2 size={22} />Link</button>
                                <button className="ribbon-btn ribbon-tile" onClick={insertDate} title="Insert today's date"><Calendar size={22} />Date</button>
                                <button className="ribbon-btn ribbon-tile" onClick={insertPageNumber} title="Insert the page number"><Hash size={22} />Page no.</button>
                                <RibbonMenu open={openMenu === 'symbols'} onToggle={() => toggleMenu('symbols')} triggerClass="ribbon-btn ribbon-tile" title="Insert a symbol" trigger={<><span className="ribbon-tile-glyph">Ω</span>Symbol</>}>
                                  <div className="ribbon-pop-title">Symbols</div>
                                  <div className="ribbon-pop-palette symbols">
                                    {QUICK_SYMBOLS.map(sym => <button key={sym} className="symbol-btn" onClick={() => { insertSymbol(sym); setOpenMenu(null) }} title={`Insert ${sym}`}>{sym}</button>)}
                                  </div>
                                </RibbonMenu>
                              </div>
                              <div className="ribbon-group-label">Text</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={insertTOC} title="Insert a table of contents"><ListTree size={22} />Contents</button>
                                <button className="ribbon-btn ribbon-tile" onClick={insertFootnote} title="Insert a footnote"><StickyNote size={22} />Footnote</button>
                              </div>
                              <div className="ribbon-group-label">References</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={insertMergeField} title="Insert a merge field"><Users size={22} />Field</button>
                                <button className="ribbon-btn ribbon-tile" onClick={finishMerge} title="Fill the fields in and export"><Send size={22} />Merge</button>
                              </div>
                              <div className="ribbon-group-label">Mail merge</div>
                            </div>
                          </>
                        )}

                        {tabNow === 'Layout' && (
                          <>
                            {lockNotice}
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <div className="ribbon-field">
                                  <span>Margins</span>
                                  <div className="seg" role="group" aria-label="Margins">
                                    {MARGIN_OPTIONS.map(m => (
                                      <button key={m.id} className={(active.margins || 'normal') === m.id ? 'seg-btn on' : 'seg-btn'} aria-pressed={(active.margins || 'normal') === m.id} onClick={() => setMargins(m.id)}>{m.label}</button>
                                    ))}
                                  </div>
                                </div>
                                <div className="ribbon-field">
                                  <span>Orientation</span>
                                  <div className="seg" role="group" aria-label="Orientation">
                                    <button className={active.orientation !== 'landscape' ? 'seg-btn on' : 'seg-btn'} aria-pressed={active.orientation !== 'landscape'} onClick={() => setOrientationTo('portrait')}><RectangleVertical size={13} /> Portrait</button>
                                    <button className={active.orientation === 'landscape' ? 'seg-btn on' : 'seg-btn'} aria-pressed={active.orientation === 'landscape'} onClick={() => setOrientationTo('landscape')}><RectangleHorizontal size={13} /> Landscape</button>
                                  </div>
                                </div>
                              </div>
                              <div className="ribbon-group-label">Page setup</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <div className="ribbon-field">
                                  <span>Columns</span>
                                  <div className="seg" role="group" aria-label="Columns">
                                    {[1, 2, 3].map(n => (
                                      <button key={n} className={(active.columns || 1) === n ? 'seg-btn on' : 'seg-btn'} aria-pressed={(active.columns || 1) === n} onClick={() => setColumnCount(n)}>{n}</button>
                                    ))}
                                  </div>
                                </div>
                                <label className="ribbon-field">
                                  <span>Line spacing</span>
                                  <select className="ribbon-select ribbon-select-narrow" aria-label="Line spacing" value={active.lineSpacing} onChange={(e) => setLineSpacing(Number(e.target.value))}>
                                    <option value={1}>1.0</option>
                                    <option value={1.15}>1.15</option>
                                    <option value={1.5}>1.5</option>
                                    <option value={1.8}>1.8</option>
                                    <option value={2}>2.0</option>
                                  </select>
                                </label>
                              </div>
                              <div className="ribbon-group-label">Text layout</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content ribbon-group-stacked">
                                <div className="ribbon-field">
                                  <span>Accent</span>
                                  <div className="ribbon-swatches">
                                    {ACCENT_COLORS.map(c => (
                                      <button key={c} className={active.accentColor === c ? 'color-swatch on' : 'color-swatch'} style={{ background: c }} onClick={() => setAccentColor(c)} title={c} aria-label={`Accent ${c}`} aria-pressed={active.accentColor === c} />
                                    ))}
                                    {active.accentColor && <button className="ribbon-btn" onClick={() => setAccentColor(null)} title="Reset colour" aria-label="Reset colour"><Eraser size={13} /></button>}
                                  </div>
                                </div>
                                <div className="ribbon-row">
                                  <button className="ribbon-btn ribbon-btn-labeled" onClick={cyclePageBorder} title="Change the page border"><Square size={14} />Border: {active.pageBorder === 'none' || !active.pageBorder ? 'none' : active.pageBorder}</button>
                                  <button className={active.watermark ? 'ribbon-btn ribbon-btn-labeled on' : 'ribbon-btn ribbon-btn-labeled'} onClick={setWatermarkText} title="Add or change a watermark"><Type size={14} />{active.watermark ? `Watermark: ${active.watermark}` : 'Watermark'}</button>
                                  {theme === 'diary' && <button className="ribbon-btn ribbon-btn-labeled" onClick={() => setPhotoPickerOpen(o => !o)} title="Choose the cover photo"><ImageIcon size={14} />Cover photo</button>}
                                </div>
                              </div>
                              <div className="ribbon-group-label">Page look</div>
                            </div>
                          </>
                        )}

                        {tabNow === 'Review' && (
                          <>
                            <div className="ribbon-group">
                              <div className="ribbon-group-content">
                                <button className={spellCheckOn ? 'ribbon-btn ribbon-tile on' : 'ribbon-btn ribbon-tile'} aria-pressed={spellCheckOn} onClick={() => { setSpellCheckOn(s => !s); setToast(spellCheckOn ? 'Spell check off' : 'Spell check on') }} title="Underline misspelled words"><SpellCheck size={22} />Spelling</button>
                                <button className="ribbon-btn ribbon-tile" onClick={() => setToast(`${wordCount(allHtml(active))} words · ${charCount(allHtml(active))} characters`)} title="Words and characters"><Hash size={22} />{wordCount(allHtml(active))} words</button>
                              </div>
                              <div className="ribbon-group-label">Proofing</div>
                            </div>
                            <div className="ribbon-group" inert={!editable}>
                              <div className="ribbon-group-content">
                                <button className="ribbon-btn ribbon-tile" onClick={insertComment} title="Add a comment"><MessageSquarePlus size={22} />Comment</button>
                              </div>
                              <div className="ribbon-group-label">Comments</div>
                            </div>
                          </>
                        )}

                        {tabNow === 'View' && (
                          <>
                            {!pagesActive && (
                              <div className="ribbon-group">
                                <div className="ribbon-group-content">
                                  <button className="ribbon-btn ribbon-tile" onClick={zoomOut} disabled={zoom <= 50} title="Zoom out"><ZoomOut size={22} />Zoom out</button>
                                  <button className="ribbon-btn ribbon-tile ribbon-tile-value" onClick={() => changeZoom(100)} title="Back to 100%"><span className="ribbon-tile-number">{zoom}%</span>Reset</button>
                                  <button className="ribbon-btn ribbon-tile" onClick={zoomIn} disabled={zoom >= 200} title="Zoom in"><ZoomIn size={22} />Zoom in</button>
                                </div>
                                <div className="ribbon-group-label">Zoom</div>
                              </div>
                            )}
                            <div className="ribbon-group">
                              <div className="ribbon-group-content">
                                <button className={!readingView ? 'ribbon-btn ribbon-tile on' : 'ribbon-btn ribbon-tile'} aria-pressed={!readingView} onClick={() => setReadingView(false)} title="Edit the document"><PenLine size={22} />Editing</button>
                                <button className={readingView ? 'ribbon-btn ribbon-tile on' : 'ribbon-btn ribbon-tile'} aria-pressed={readingView} onClick={() => setReadingView(true)} title="Read without distractions"><BookOpen size={22} />Reading</button>
                                <button className={sidebarCollapsed ? 'ribbon-btn ribbon-tile on' : 'ribbon-btn ribbon-tile'} aria-pressed={sidebarCollapsed} onClick={() => setSidebarCollapsed(s => !s)} title="Show or hide the folder list">{sidebarCollapsed ? <PanelLeft size={22} /> : <PanelLeftClose size={22} />}Folders</button>
                              </div>
                              <div className="ribbon-group-label">Show</div>
                            </div>
                            <div className="ribbon-group">
                              <div className="ribbon-group-content" role="radiogroup" aria-label="Theme">
                                {THEMES.map(t => (
                                  <button key={t} role="radio" aria-checked={theme === t} className={theme === t ? 'ribbon-btn ribbon-tile on' : 'ribbon-btn ribbon-tile'} onClick={() => setTheme(t)} title={THEME_META[t].label}>
                                    <ThemeIcon theme={t} size={22} />{THEME_META[t].label.replace(' mode', '')}
                                  </button>
                                ))}
                              </div>
                              <div className="ribbon-group-label">Theme</div>
                            </div>
                          </>
                        )}
                      </div>
                    )}
                  </div>
                  )}

                  {mobileFind && (
                    <div className="find-panel" role="search">
                      <div className="find-row">
                        <SearchIcon size={16} />
                        <input
                          ref={findInputRef}
                          value={findText}
                          onChange={(e) => { setFindText(e.target.value); setFindIdx(0) }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') { e.preventDefault(); stepFind(e.shiftKey ? -1 : 1) }
                            else if (e.key === 'Escape') { e.stopPropagation(); closeFind() }
                          }}
                          placeholder="Find in document"
                          aria-label="Find in document"
                          enterKeyHint="search"
                          autoFocus
                        />
                        <span className="find-break" aria-hidden="true" />
                        <span className="find-count" aria-live="polite">{findText ? (findCount ? `${Math.min(findIdx, findCount - 1) + 1} of ${findCount}` : 'No results') : ''}</span>
                        <button type="button" className="find-step" onClick={() => stepFind(-1)} disabled={!findCount} aria-label="Previous match"><ChevronUp size={17} /></button>
                        <button type="button" className="find-step" onClick={() => stepFind(1)} disabled={!findCount} aria-label="Next match"><ChevronDown size={17} /></button>
                        <button type="button" className={findCase ? 'find-toggle on' : 'find-toggle'} aria-pressed={findCase} onClick={() => { setFindCase(c => !c); setFindIdx(0) }} title="Match case">Aa</button>
                        <button type="button" className={findReplace ? 'find-toggle on' : 'find-toggle'} aria-pressed={findReplace} onClick={() => setFindReplace(r => !r)} title="Replace">Replace</button>
                        <button type="button" className="find-close" onClick={closeFind} aria-label="Close find"><X size={17} /></button>
                      </div>
                      {findReplace && (
                        <div className="find-row">
                          <PenLine size={16} />
                          <input
                            value={replaceText}
                            onChange={(e) => setReplaceText(e.target.value)}
                            onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); replaceCurrent() } else if (e.key === 'Escape') { e.stopPropagation(); closeFind() } }}
                            placeholder="Replace with"
                            aria-label="Replace with"
                            enterKeyHint="done"
                          />
                          <button type="button" className="find-text-btn" onClick={replaceCurrent} disabled={!findCount}>Replace</button>
                          <button type="button" className="find-text-btn" onClick={replaceAll} disabled={!findCount}>Replace all</button>
                        </div>
                      )}
                    </div>
                  )}

                  <section className={['canvas', pagesActive ? 'pages-view' : '', wordLayout ? 'word-layout' : '', 'paginated'].filter(Boolean).join(' ')} ref={canvasRef}>
                    {isMobile && activePages.length > 1 && (
                      <div className={pageHud ? 'sn-page-hud on' : 'sn-page-hud'} aria-hidden="true"><span>{activePageIndex + 1} / {activePages.length}</span></div>
                    )}
                    <div className="canvas-stack" style={{ zoom: wordLayout ? fitScale * zoom / 100 : zoom / 100, width: pagesActive && sheetW ? sheetW : undefined }}>
                      {activePages.map((page, index) => (
                        <div
                          key={page.id}
                          className={active.orientation === 'landscape' ? 'canvas-page-wrap orientation-landscape' : 'canvas-page-wrap'}
                        >
                          <div className="page-meta">
                            <span>Page {index + 1} of {activePages.length}</span>
                            {activePages.length > 1 && !active.locked && !readingView && (
                              <button className="page-remove-btn" onClick={() => deletePage(index)} title={`Delete page ${index + 1}`} aria-label={`Delete page ${index + 1}`}><Trash2 size={13} /> Delete page</button>
                            )}
                          </div>
                          <div
                            className={[
                              'canvas-page',
                              index === activePageIndex ? 'is-current' : '',
                              `margins-${active.margins || 'normal'}`,
                              active.pageBorder && active.pageBorder !== 'none' ? `page-border-${active.pageBorder}` : '',
                              active.accentColor ? 'has-accent' : '',
                            ].filter(Boolean).join(' ')}
                            style={active.accentColor ? { '--page-accent': active.accentColor } : undefined}
                            data-page={`${index + 1} / ${activePages.length}`}
                            onMouseDown={(e) => {
                              setActivePageIndex(index)
                              const body = pageRefs.current[index]
                              // a click in the empty part of a page puts the caret at the end of its text
                              if (e.target === e.currentTarget && body && !active.locked && !readingView && e.clientY > body.getBoundingClientRect().top) {
                                e.preventDefault()
                                body.focus()
                                const r = document.createRange()
                                r.selectNodeContents(body)
                                r.collapse(false)
                                const sel = window.getSelection()
                                sel.removeAllRanges()
                                sel.addRange(r)
                              }
                            }}
                          >
                            {active.watermark && (
                              <div className="page-watermark" aria-hidden="true">{active.watermark}</div>
                            )}
                            {theme === 'diary' && index === 0 && (
                              <div className="diary-photo-wrap" ref={photoPickerRef}>
                                <button className="diary-photo" onClick={() => setPhotoPickerOpen(o => !o)} title="Change photo">
                                  <span className="diary-photo-tape" aria-hidden="true" />
                                  <img src={(PHOTO_OPTIONS.find(p => p.id === active.photo) ?? PHOTO_OPTIONS[0]).src} alt="" />
                                </button>
                                <Presence show={photoPickerOpen}>{photoPickerOpen && (
                                  <div className="diary-photo-menu">
                                    {PHOTO_OPTIONS.map(p => (
                                      <button key={p.id} className={active.photo === p.id ? 'diary-photo-option on' : 'diary-photo-option'} onClick={() => setActivePhoto(p.id)} title={p.label}>
                                        <img src={p.src} alt={p.label} />
                                      </button>
                                    ))}
                                  </div>
                                )}</Presence>
                              </div>
                            )}
                            {index === 0 && (
                              <>
                                <div className="canvas-rule" aria-hidden="true" style={active.accentColor ? { background: active.accentColor } : undefined}></div>
                                <input
                                  className="canvas-title"
                                  value={active.name}
                                  onChange={(e) => renameActive(e.target.value)}
                                  placeholder="Title"
                                  aria-label="Document title"
                                  onKeyDown={(e) => { if (e.key === 'Enter' && !e.nativeEvent.isComposing) { e.preventDefault(); focusBodyStart() } }}
                                  disabled={active.locked || readingView}
                                />
                              </>
                            )}
                            <div
                              ref={(el) => { pageRefs.current[index] = el }}
                              className="canvas-input"
                              contentEditable={!active.locked && !readingView}
                              suppressContentEditableWarning
                              spellCheck={spellCheckOn}
                              onFocus={() => setActivePageIndex(index)}
                              onClick={(e) => { const m = e.target.closest?.('.doc-comment'); if (m) openComment(m) }}
                              onKeyDown={handleEditorKeyDown}
                              onInput={(e) => {
                                persistContent()
                                const ne = e.nativeEvent
                                if (!ne.isComposing) paginate({ shrink: /^delete/.test(ne.inputType || '') })
                              }}
                              onCompositionEnd={() => paginate({})}
                              style={{
                                fontFamily: font,
                                lineHeight: active.lineSpacing || undefined,
                                columnCount: active.columns > 1 ? active.columns : undefined,
                                columnGap: active.columns > 1 ? '2.2em' : undefined,
                              }}
                              aria-label={`Page ${index + 1} body`}
                            />
                          </div>
                        </div>
                      ))}
                    </div>

                    {!readingView && (
                      <div className="new-page-row">
                        <button className="new-page-btn" onClick={addPage} title="Add another page to this document"><Plus size={15} /> New page</button>
                      </div>
                    )}

                    <div className="canvas-status">
                      <div className="canvas-status-left">
                        <span>Page {activePageIndex + 1} of {activePages.length}</span>
                        <span className="canvas-status-sep" />
                        <span>{wordCount(allHtml(active))} words</span>
                        <span className="canvas-status-sep" />
                        <span className="canvas-status-item">
                          <span className={saveState === 'saved' ? 'canvas-status-icon saved' : 'canvas-status-icon unsaved'} aria-hidden="true">{saveState === 'saved' ? <CircleCheck size={12} /> : <CircleDot size={12} />}</span>
                          {saveState === 'saved' ? 'Saved' : 'Unsaved'}
                        </span>
                        <span className="canvas-status-sep" />
                        <span>English (United States)</span>
                      </div>
                      <div className="canvas-status-right">
                        <button className={!readingView ? 'canvas-status-btn active' : 'canvas-status-btn'} onClick={() => setReadingView(false)} title="Editing view" aria-label="Editing view"><PenLine size={13} /></button>
                        <button className={readingView ? 'canvas-status-btn active' : 'canvas-status-btn'} onClick={() => setReadingView(true)} title="Reading view" aria-label="Reading view"><BookOpen size={13} /></button>
                        <span className="canvas-status-sep" />
                        <div className="zoom-control">
                          <button className="zoom-btn" onClick={zoomOut} title="Zoom out" aria-label="Zoom out"><ZoomOut size={13} /></button>
                          <input className="zoom-slider" type="range" min="50" max="200" step="10" value={zoom} onChange={(e) => setZoom(Number(e.target.value))} aria-label="Zoom level" />
                          <button className="zoom-btn" onClick={zoomIn} title="Zoom in" aria-label="Zoom in"><ZoomIn size={13} /></button>
                          <span className="zoom-label">{zoom}%</span>
                        </div>
                      </div>
                    </div>
                    {zoomHudOn && <div className="zoom-hud" role="status" aria-live="polite">{zoom}%</div>}
                    {toast && <div className="toast" role="status" aria-live="polite">{toast}</div>}
                  </section>

                  <Presence show={isMobile && mobileRibbon && !readingView && !active.locked}>{isMobile && mobileRibbon && !readingView && !active.locked && (
                    <div className="m-sheet" id="m-sheet" role="region" aria-label="Formatting">
                      <div className="m-sheet-head">
                        <div className="m-sheet-tabs" role="tablist" aria-label="Formatting sections">
                          {M_SHEET_TABS.map(({ id, label, Icon }) => (
                            <button key={id} role="tab" aria-selected={mSheetTab === id} className={mSheetTab === id ? 'on' : undefined} onMouseDown={(e) => e.preventDefault()} onClick={() => setMSheetTab(id)}>
                              <Icon size={18} /><span>{label}</span>
                            </button>
                          ))}
                        </div>
                        <button className="m-sheet-close" onMouseDown={(e) => e.preventDefault()} onClick={() => setMobileRibbon(false)} aria-label="Close formatting options"><ChevronDown size={22} /></button>
                      </div>
                      <div key={mSheetTab} className="m-sheet-body" role="tabpanel" onMouseDown={keepSelection}>
                        {mSheetTab === 'Text' && (
                          <>
                            <div className="m-sec">
                              <div className="m-row">
                                <select className="m-select m-select-font" aria-label="Font" value={fmt.fontName || font} onChange={(e) => { setFont(e.target.value); exec('fontName', e.target.value) }}>
                                  {FONTS.map(f => <option key={f} value={f}>{f.split(',')[0].replace(/"/g, '')}</option>)}
                                </select>
                                <select className="m-select m-select-size" aria-label="Font size" value={fmt.fontSize || '3'} onChange={(e) => exec('fontSize', e.target.value)}>
                                  {SIZES.map(sz => <option key={sz.value} value={sz.value}>{sz.label}</option>)}
                                </select>
                              </div>
                              <div className="m-toggles">
                                <button className={fmt.bold ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.bold} onClick={() => exec('bold')} aria-label="Bold"><Bold size={20} strokeWidth={2.6} /></button>
                                <button className={fmt.italic ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.italic} onClick={() => exec('italic')} aria-label="Italic"><Italic size={20} /></button>
                                <button className={fmt.underline ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.underline} onClick={() => exec('underline')} aria-label="Underline"><Underline size={20} /></button>
                                <button className={fmt.strike ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.strike} onClick={() => exec('strikeThrough')} aria-label="Strikethrough"><Strikethrough size={20} /></button>
                              </div>
                              <div className="m-grid-2">
                                <button className="m-btn" onClick={() => stepFontSize(-1)}><span className="font-step">A<Minus size={10} strokeWidth={3} /></span> Smaller</button>
                                <button className="m-btn" onClick={() => stepFontSize(1)}><span className="font-step">A<Plus size={10} strokeWidth={3} /></span> Larger</button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Text colour</div>
                              <div className="m-swatches">
                                {TEXT_COLORS.map(c => <button key={c} className={fgColor === c ? 'm-sw on' : 'm-sw'} style={{ background: c }} aria-label={`Text colour ${c}`} aria-pressed={fgColor === c} onClick={() => { setFgColor(c); exec('foreColor', c) }} />)}
                                <label className="m-sw m-sw-custom" aria-label="Custom text colour"><Plus size={16} /><input type="color" value={fgColor} onChange={(e) => { setFgColor(e.target.value); exec('foreColor', e.target.value) }} /></label>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Highlight</div>
                              <div className="m-swatches">
                                {HIGHLIGHTS.map(c => <button key={c} className={hlColor === c ? 'm-sw on' : 'm-sw'} style={{ background: c }} aria-label={`Highlight ${c}`} aria-pressed={hlColor === c} onClick={() => { setHlColor(c); exec('hiliteColor', c) }} />)}
                                <button className="m-sw m-sw-none" aria-label="Remove highlight" onClick={() => exec('hiliteColor', 'transparent')}><Eraser size={16} /></button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">More text options</div>
                              <div className="m-grid-2">
                                <button className={fmt.sub ? 'm-btn on' : 'm-btn'} aria-pressed={!!fmt.sub} onClick={() => exec('subscript')}>Subscript</button>
                                <button className={fmt.sup ? 'm-btn on' : 'm-btn'} aria-pressed={!!fmt.sup} onClick={() => exec('superscript')}>Superscript</button>
                                <button className="m-btn" disabled={!hasSel} onClick={() => changeCase()}><CaseSensitive size={17} /> Change case</button>
                                <button className="m-btn" onClick={() => { exec('removeFormat'); setToast('Formatting cleared') }}><Eraser size={17} /> Clear format</button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Clipboard</div>
                              <div className="m-grid-4">
                                <button className="m-tile" onClick={pasteFromClipboard}><Clipboard size={21} />Paste</button>
                                <button className="m-tile" onClick={() => copyOrCut('cut')} disabled={!hasSel}><Scissors size={21} />Cut</button>
                                <button className="m-tile" onClick={() => copyOrCut('copy')} disabled={!hasSel}><Copy size={21} />Copy</button>
                                <button className="m-tile" onClick={() => exec('selectAll')}><MousePointer2 size={21} />Select all</button>
                              </div>
                            </div>
                          </>
                        )}

                        {mSheetTab === 'Paragraph' && (
                          <>
                            <div className="m-sec">
                              <div className="m-label">Style</div>
                              <div className="m-grid-2">
                                {STYLE_PRESETS.map(preset => (
                                  <button key={preset.id} className={(fmt.block || 'p') === preset.block ? 'm-style on' : 'm-style'} data-style={preset.id} aria-pressed={(fmt.block || 'p') === preset.block} onClick={() => applyStyle(preset)}>
                                    <span className="m-style-preview">{preset.preview}</span>
                                    <span className="m-style-label">{preset.label}</span>
                                  </button>
                                ))}
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Alignment</div>
                              <div className="m-toggles">
                                <button className={fmt.justifyLeft ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.justifyLeft} onClick={() => exec('justifyLeft')} aria-label="Align left"><AlignLeft size={20} /></button>
                                <button className={fmt.justifyCenter ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.justifyCenter} onClick={() => exec('justifyCenter')} aria-label="Align centre"><AlignCenter size={20} /></button>
                                <button className={fmt.justifyRight ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.justifyRight} onClick={() => exec('justifyRight')} aria-label="Align right"><AlignRight size={20} /></button>
                                <button className={fmt.justifyFull ? 'm-tog on' : 'm-tog'} aria-pressed={!!fmt.justifyFull} onClick={() => exec('justifyFull')} aria-label="Justify"><AlignJustify size={20} /></button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Lists and indent</div>
                              <div className="m-grid-4">
                                <button className={fmt.ul ? 'm-tile on' : 'm-tile'} aria-pressed={!!fmt.ul} onClick={() => exec('insertUnorderedList')}><List size={21} />Bullets</button>
                                <button className={fmt.ol ? 'm-tile on' : 'm-tile'} aria-pressed={!!fmt.ol} onClick={() => exec('insertOrderedList')}><ListOrdered size={21} />Numbers</button>
                                <button className="m-tile" onClick={() => exec('outdent')}><IndentDecrease size={21} />Outdent</button>
                                <button className="m-tile" onClick={() => exec('indent')}><IndentIncrease size={21} />Indent</button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Line spacing</div>
                              <div className="m-seg" role="group" aria-label="Line spacing">
                                {[1, 1.15, 1.5, 2].map(n => (
                                  <button key={n} className={Number(active.lineSpacing) === n ? 'on' : undefined} aria-pressed={Number(active.lineSpacing) === n} onClick={() => setLineSpacing(n)}>{n === 1 ? '1.0' : n === 2 ? '2.0' : n}</button>
                                ))}
                              </div>
                            </div>
                          </>
                        )}

                        {mSheetTab === 'Insert' && (
                          <>
                            <div className="m-sec">
                              <div className="m-label">Add</div>
                              <div className="m-grid-4">
                                <button className="m-tile" onClick={insertPicture}><ImageIcon size={21} />Picture</button>
                                <button className="m-tile" onClick={insertTable}><Table size={21} />Table</button>
                                <button className="m-tile" onClick={insertDivider}><Minus size={21} />Divider</button>
                                <button className="m-tile" onClick={insertLink}><Link2 size={21} />Link</button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Text</div>
                              <div className="m-grid-4">
                                <button className="m-tile" onClick={insertDate}><Calendar size={21} />Date</button>
                                <button className="m-tile" onClick={insertPageNumber}><Hash size={21} />Page no.</button>
                                <button className={mSymbolsOpen ? 'm-tile on' : 'm-tile'} aria-pressed={mSymbolsOpen} onClick={() => setMSymbolsOpen(o => !o)}><span className="m-tile-glyph">&amp;</span>Symbol</button>
                                <button className="m-tile" onClick={insertComment}><MessageSquarePlus size={21} />Comment</button>
                              </div>
                              {mSymbolsOpen && (
                                <div className="m-swatches m-symbols">
                                  {QUICK_SYMBOLS.map(sym => <button key={sym} className="m-symbol" onClick={() => insertSymbol(sym)} aria-label={`Insert ${sym}`}>{sym}</button>)}
                                </div>
                              )}
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Pages</div>
                              <div className="m-grid-2">
                                <button className="m-btn" onClick={addPage}><FilePlus2 size={17} /> New page</button>
                                <button className="m-btn danger" onClick={() => deletePage(activePageIndex)} disabled={activePages.length <= 1}><Trash2 size={17} /> Delete page {activePageIndex + 1}</button>
                              </div>
                            </div>
                            <details className="m-more">
                              <summary>More: contents, footnotes, mail merge</summary>
                              <div className="m-grid-4">
                                <button className="m-tile" onClick={insertTOC}><ListTree size={21} />Contents</button>
                                <button className="m-tile" onClick={insertFootnote}><StickyNote size={21} />Footnote</button>
                                <button className="m-tile" onClick={insertMergeField}><Users size={21} />Field</button>
                                <button className="m-tile" onClick={finishMerge}><Send size={21} />Merge</button>
                              </div>
                            </details>
                          </>
                        )}

                        {mSheetTab === 'Page' && (
                          <>
                            <div className="m-sec">
                              <div className="m-label">Margins</div>
                              <div className="m-seg" role="group" aria-label="Margins">
                                {MARGIN_OPTIONS.map(m => (
                                  <button key={m.id} className={(active.margins || 'normal') === m.id ? 'on' : undefined} aria-pressed={(active.margins || 'normal') === m.id} onClick={() => setMargins(m.id)}>{m.label}</button>
                                ))}
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Orientation</div>
                              <div className="m-seg" role="group" aria-label="Orientation">
                                <button className={active.orientation !== 'landscape' ? 'on' : undefined} aria-pressed={active.orientation !== 'landscape'} onClick={() => setOrientationTo('portrait')}><RectangleVertical size={16} /> Portrait</button>
                                <button className={active.orientation === 'landscape' ? 'on' : undefined} aria-pressed={active.orientation === 'landscape'} onClick={() => setOrientationTo('landscape')}><RectangleHorizontal size={16} /> Landscape</button>
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Columns</div>
                              <div className="m-seg" role="group" aria-label="Columns">
                                {[1, 2, 3].map(n => (
                                  <button key={n} className={(active.columns || 1) === n ? 'on' : undefined} aria-pressed={(active.columns || 1) === n} onClick={() => setColumnCount(n)}>{n}</button>
                                ))}
                              </div>
                            </div>
                            <div className="m-sec">
                              <div className="m-label">Page look</div>
                              <div className="m-swatches">
                                {ACCENT_COLORS.map(c => <button key={c} className={active.accentColor === c ? 'm-sw on' : 'm-sw'} style={{ background: c }} aria-label={`Accent colour ${c}`} aria-pressed={active.accentColor === c} onClick={() => setAccentColor(c)} />)}
                                {active.accentColor && <button className="m-sw m-sw-none" aria-label="Reset accent colour" onClick={() => setAccentColor(null)}><Eraser size={16} /></button>}
                              </div>
                              <div className="m-grid-2">
                                <button className="m-btn" onClick={cyclePageBorder}><Square size={16} /> Border: {active.pageBorder === 'none' || !active.pageBorder ? 'none' : active.pageBorder}</button>
                                <button className={active.watermark ? 'm-btn on' : 'm-btn'} onClick={setWatermarkText}><Type size={16} /> {active.watermark ? 'Watermark on' : 'Watermark'}</button>
                                {theme === 'diary' && <button className="m-btn" onClick={() => setPhotoPickerOpen(o => !o)}><ImageIcon size={16} /> Cover photo</button>}
                              </div>
                            </div>
                          </>
                        )}
                      </div>
                    </div>
                  )}</Presence>

                  {isMobile && readingView && (
                    <button className="m-read-exit" onClick={() => setReadingView(false)} aria-label="Exit reading view and edit"><PenLine size={18} /> Edit</button>
                  )}

                  {!readingView && !active.locked && (
                    <div className="m-format" role="toolbar" aria-label="Quick formatting">
                      <div className="m-format-history">
                        <button onMouseDown={(e) => e.preventDefault()} onClick={() => exec('undo')} disabled={!canUndo} aria-label="Undo"><Undo2 size={21} /></button>
                        <button onMouseDown={(e) => e.preventDefault()} onClick={() => exec('redo')} disabled={!canRedo} aria-label="Redo"><Redo2 size={21} /></button>
                      </div>
                      <div className="m-format-scroll">
                        <button className={fmt.bold ? 'on' : undefined} aria-pressed={!!fmt.bold} onMouseDown={(e) => e.preventDefault()} onClick={() => exec('bold')} aria-label="Bold"><Bold size={20} strokeWidth={2.6} /></button>
                        <button className={fmt.italic ? 'on' : undefined} aria-pressed={!!fmt.italic} onMouseDown={(e) => e.preventDefault()} onClick={() => exec('italic')} aria-label="Italic"><Italic size={20} /></button>
                        <button className={fmt.underline ? 'on' : undefined} aria-pressed={!!fmt.underline} onMouseDown={(e) => e.preventDefault()} onClick={() => exec('underline')} aria-label="Underline"><Underline size={20} /></button>
                        <button className={fmt.ul ? 'on' : undefined} aria-pressed={!!fmt.ul} onMouseDown={(e) => e.preventDefault()} onClick={() => exec('insertUnorderedList')} aria-label="Bulleted list"><List size={21} /></button>
                        <label className="m-format-color" aria-label="Highlight colour" onMouseDown={(e) => e.preventDefault()}>
                          <Highlighter size={19} />
                          <span className="m-format-swatch" style={{ background: hlColor }} />
                          <input type="color" value={hlColor} onChange={(e) => { setHlColor(e.target.value); exec('hiliteColor', e.target.value) }} />
                        </label>
                      </div>
                      <button className={mobileRibbon ? 'm-format-expand m-format-pill on' : 'm-format-expand m-format-pill'} onClick={() => { setMobileRibbon(o => !o); setMobileMore(false); setMobileFind(false) }} aria-label="Formatting options" aria-expanded={mobileRibbon} aria-controls="m-sheet" title="Formatting options"><span className="m-format-aa">Aa</span>{mobileRibbon ? <ChevronDown size={16} /> : <ChevronUp size={16} />}</button>
                    </div>
                  )}
                </div>
              )}

              {/* always mounted so Import and Insert Picture work from the editor as well as the home screen */}
              <input ref={importInputRef} type="file" accept=".txt,.md,.html,.docx" hidden onChange={handleImport} />
              <input ref={imageInputRef} type="file" accept="image/*" hidden onChange={handlePicture} />

              {appView !== 'home' && active && buddyOn && <WritingBuddy onHide={() => toggleBuddy(false)} size={BUDDY_SIZES[buddySize]} reactToTyping={buddyReact} />}

              {appView === 'home' && isMobile && catOn && !selectionMode && <HomeCat onHide={() => toggleCat(false)} size={CAT_SIZES[catSize]} movement={catMove} place={catPlace} />}

              <Presence show={catSheetOpen}>{catSheetOpen && (
                <div className="sheet-scrim bs-scrim cs-scrim" onClick={() => setCatSheetOpen(false)} onKeyDown={(e) => { if (e.key === 'Escape') { e.stopPropagation(); setCatSheetOpen(false) } }}>
                  <div className="sheet bs-sheet" role="dialog" aria-modal="true" aria-label="Home cat" onClick={(e) => e.stopPropagation()}>
                    <div className="sheet-grab" aria-hidden="true" />
                    <div className="fc-head">
                      <h3 className="sheet-title">Home cat</h3>
                      <button type="button" className="fc-done" onClick={() => setCatSheetOpen(false)}>Done</button>
                    </div>
                    <div className="bs-body">
                      <button type="button" role="switch" aria-checked={catOn} className={catOn ? 'bs-row on' : 'bs-row'} onClick={() => toggleCat(!catOn, true)}>
                        <span className="bs-row-text"><span className="bs-row-name">Show on home screen</span><span className="bs-row-sub">Tap to pet, drag to move, hold to hide</span></span>
                        <span className="bs-switch" aria-hidden="true"><span /></span>
                      </button>
                      <div className={catOn ? 'bs-group' : 'bs-group is-off'} aria-disabled={!catOn}>
                        <div className="bs-label" id="cs-size-label">Size</div>
                        <div className="bs-size" role="radiogroup" aria-labelledby="cs-size-label">
                          {Object.keys(CAT_SIZES).map(k => {
                            const ph = Math.round(CAT_SIZES[k] * 0.5), pw = catWidth(ph)
                            return (
                              <button key={k} type="button" role="radio" aria-checked={catSize === k} disabled={!catOn} className={catSize === k ? 'bs-size-opt on' : 'bs-size-opt'} onClick={() => setCatSize(k)}>
                                <span className="bs-size-pic" aria-hidden="true" style={{ width: pw, height: ph, backgroundImage: `url(${CAT_SPRITE})`, backgroundSize: `${pw * 2}px ${ph}px` }} />
                                <span>{CAT_SIZE_NAMES[k]}</span>
                              </button>
                            )
                          })}
                        </div>
                        <div className="bs-label" id="cs-move-label">Movement</div>
                        <div className="cs-list" role="radiogroup" aria-labelledby="cs-move-label">
                          {Object.keys(CAT_MOVES).map(k => (
                            <button key={k} type="button" role="radio" aria-checked={catMove === k} disabled={!catOn} className={catMove === k ? 'bs-row cs-opt on' : 'bs-row cs-opt'} onClick={() => setCatMove(k)}>
                              <span className="bs-row-text"><span className="bs-row-name">{CAT_MOVES[k].name}</span><span className="bs-row-sub">{CAT_MOVES[k].sub}</span></span>
                              <span className="cs-radio" aria-hidden="true">{catMove === k && <Check size={15} />}</span>
                            </button>
                          ))}
                        </div>
                        {typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches && <div className="cs-note">Your phone has Reduce motion turned on, so the cat stays still.</div>}
                        <div className="bs-label" id="cs-place-label">{catMove === 'still' ? 'Where it sits' : 'Where it walks'}</div>
                        <div className="cs-seg" role="radiogroup" aria-labelledby="cs-place-label">
                          {Object.keys(CAT_PLACES).map(k => (
                            <button key={k} type="button" role="radio" aria-checked={catPlace === k} disabled={!catOn} className={catPlace === k ? 'cs-seg-opt on' : 'cs-seg-opt'} onClick={() => setCatPlace(k)}>
                              <span className="cs-strip" aria-hidden="true"><span className={'cs-strip-zone z-' + k + (catMove === 'still' && k !== 'all' ? ' is-spot' : '')} /></span>
                              <span>{catMove === 'still' && k === 'all' ? 'Any spot' : CAT_PLACES[k]}</span>
                            </button>
                          ))}
                        </div>
                        <div className="cs-note">{catMove === 'still' ? 'Drag the cat anywhere and let go: it lands on an entry card or the floor and stays there.' : 'This sets its spot on the floor. It also climbs onto your entry cards, and you can drop it anywhere.'} It always stays clear of the New entry button.</div>
                      </div>
                    </div>
                  </div>
                </div>
              )}</Presence>

              <Presence show={buddySheetOpen}>{buddySheetOpen && (
                <div className="sheet-scrim bs-scrim" onClick={() => setBuddySheetOpen(false)} onKeyDown={(e) => { if (e.key === 'Escape') { e.stopPropagation(); setBuddySheetOpen(false) } }}>
                  <div className="sheet bs-sheet" role="dialog" aria-modal="true" aria-label="Writing buddy" onClick={(e) => e.stopPropagation()}>
                    <div className="sheet-grab" aria-hidden="true" />
                    <div className="fc-head">
                      <h3 className="sheet-title">Writing buddy</h3>
                      <button type="button" className="fc-done" onClick={() => setBuddySheetOpen(false)}>Done</button>
                    </div>
                    <div className="bs-body">
                      <button type="button" role="switch" aria-checked={buddyOn} className={buddyOn ? 'bs-row on' : 'bs-row'} onClick={() => toggleBuddy(!buddyOn, true)}>
                        <span className="bs-row-text"><span className="bs-row-name">Show in editor</span><span className="bs-row-sub">Tap to play, drag to move, hold to hide</span></span>
                        <span className="bs-switch" aria-hidden="true"><span /></span>
                      </button>
                      <div className={buddyOn ? 'bs-group' : 'bs-group is-off'} aria-disabled={!buddyOn}>
                        <div className="bs-label" id="bs-size-label">Size</div>
                        <div className="bs-size" role="radiogroup" aria-labelledby="bs-size-label">
                          {Object.keys(BUDDY_SIZES).map(k => (
                            <button key={k} type="button" role="radio" aria-checked={buddySize === k} disabled={!buddyOn} className={buddySize === k ? 'bs-size-opt on' : 'bs-size-opt'} onClick={() => setBuddySize(k)}>
                              <span className="bs-size-pic" aria-hidden="true" style={{ width: Math.round(BUDDY_SIZES[k] * 0.5), height: Math.round(BUDDY_SIZES[k] * 0.5), backgroundImage: `url(${BUDDY_SPRITE})`, backgroundSize: `${Math.round(BUDDY_SIZES[k] * 0.5) * BUDDY_FRAMES}px ${Math.round(BUDDY_SIZES[k] * 0.5)}px` }} />
                              <span>{BUDDY_SIZE_NAMES[k]}</span>
                            </button>
                          ))}
                        </div>
                        <button type="button" role="switch" aria-checked={buddyReact} disabled={!buddyOn} className={buddyReact ? 'bs-row on' : 'bs-row'} onClick={() => setBuddyReact(!buddyReact)}>
                          <span className="bs-row-text"><span className="bs-row-name">React while I type</span><span className="bs-row-sub">{typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches ? 'Paused because your phone has Reduce motion turned on' : 'A little head tilt now and then as you write'}</span></span>
                          <span className="bs-switch" aria-hidden="true"><span /></span>
                        </button>
                      </div>
                    </div>
                  </div>
                </div>
              )}</Presence>

              <Presence show={themeSheetOpen}>{themeSheetOpen && (
                <div className="sheet-scrim th-scrim" onClick={() => setThemeSheetOpen(false)}>
                  <div className="sheet th-sheet" role="dialog" aria-modal="true" aria-label="Theme" onClick={(e) => e.stopPropagation()}>
                    <div className="sheet-grab" aria-hidden="true" />
                    <div className="fc-head">
                      <h3 className="sheet-title">Theme</h3>
                      <button type="button" className="fc-done" onClick={() => setThemeSheetOpen(false)}>Done</button>
                    </div>
                    <div className="th-grid" role="radiogroup" aria-label="Theme">
                      {THEMES.map(t => {
                        const pv = THEME_PREVIEW[t]
                        return (
                          <button key={t} type="button" role="radio" aria-checked={theme === t} className={theme === t ? 'th-card on' : 'th-card'} onClick={() => setTheme(t)}>
                            <span className="th-mini" style={{ background: pv.bg }} aria-hidden="true">
                              <span className="th-mini-page" style={{ background: pv.paper }}>
                                <span style={{ background: pv.accent, width: '55%' }} />
                                <span style={{ background: pv.ink }} />
                                <span style={{ background: pv.ink, width: '80%' }} />
                              </span>
                            </span>
                            <span className="th-name">{pv.name}</span>
                          </button>
                        )
                      })}
                    </div>
                  </div>
                </div>
              )}</Presence>

              <Presence show={!!colorFolder}>{colorFolder && (
                <div className="sheet-scrim fc-scrim" onClick={() => setColorFolderId(null)} onKeyDown={(e) => { if (e.key === 'Escape') { e.stopPropagation(); setColorFolderId(null) } }}>
                  <div className="sheet fc-sheet" role="dialog" aria-modal="true" aria-label={`Color for ${colorFolder.name}`} onClick={(e) => e.stopPropagation()}>
                    <div className="sheet-grab" aria-hidden="true" />
                    <div className="fc-head">
                      <h3 className="sheet-title">{colorFolder.name}</h3>
                      <button type="button" className="fc-done" onClick={() => setColorFolderId(null)}>Done</button>
                    </div>
                    <div className="fc-grid" role="radiogroup" aria-label="Folder color">
                      {FOLDER_COLOR_CHOICES.map((c, i) => (
                        <button key={c.value} type="button" role="radio" aria-checked={colorFolder.color === c.value} aria-label={c.label} title={c.label} autoFocus={i === 0}
                          className="fc-swatch" style={{ '--sw': c.value }} onClick={() => setFolderColor(colorFolder.id, c.value, true)}>
                          {colorFolder.color === c.value && <Check size={18} strokeWidth={3} aria-hidden="true" />}
                        </button>
                      ))}
                      <label className={'fc-swatch fc-custom'} title="Custom colour" aria-label="Custom colour" style={!isThemeFolderColor(colorFolder.color) && !FOLDER_COLOR_CHOICES.some(c => c.value === colorFolder.color) ? { '--sw': colorFolder.color } : undefined}>
                        {!isThemeFolderColor(colorFolder.color) && !FOLDER_COLOR_CHOICES.some(c => c.value === colorFolder.color) ? <Check size={18} strokeWidth={3} aria-hidden="true" /> : <Plus size={18} strokeWidth={2.5} aria-hidden="true" />}
                        <input type="color" value={/^#[0-9a-f]{6}$/i.test(colorFolder.color || '') ? colorFolder.color : '#6366f1'} onChange={(e) => setFolderColor(colorFolder.id, e.target.value, true)} />
                      </label>
                    </div>
                    <button type="button" className="fc-auto" aria-pressed={isThemeFolderColor(colorFolder.color)} onClick={() => setFolderColor(colorFolder.id, null, true)}>
                      {isThemeFolderColor(colorFolder.color) ? <Check size={15} /> : <RotateCcw size={15} />} Match the theme
                    </button>
                  </div>
                </div>
              )}</Presence>

              <Presence show={!!dialog}>{dialog && (
                <div className="dlg-backdrop" onMouseDown={(e) => { if (e.target === e.currentTarget) closeDialog(dialog.kind === 'confirm' ? false : null) }}>
                  <form
                    className="dlg"
                    role={dialog.kind === 'confirm' ? 'alertdialog' : 'dialog'}
                    aria-modal="true"
                    aria-labelledby="dlg-title"
                    onSubmit={(e) => { e.preventDefault(); closeDialog(dialog.kind === 'confirm' ? true : dialog.values) }}
                    onKeyDown={(e) => {
                      if (e.key === 'Escape') { e.stopPropagation(); closeDialog(dialog.kind === 'confirm' ? false : null) }
                      else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && dialog.kind !== 'confirm') { e.preventDefault(); closeDialog(dialog.values) }
                    }}
                  >
                    <h2 id="dlg-title" className="dlg-title">{dialog.title}</h2>
                    {dialog.message && <p className="dlg-message">{dialog.message}</p>}
                    {(dialog.fields || []).map((f, i) => (
                      <label key={i} className="dlg-field">
                        {(dialog.fields.length > 1 || (f.label && f.label !== dialog.title)) && <span className="dlg-label">{f.label}</span>}
                        {f.multiline ? (
                          <textarea
                            className="dlg-input"
                            rows={4}
                            autoFocus={i === 0}
                            value={dialog.values[i]}
                            placeholder={f.placeholder}
                            onChange={(e) => { const v = e.target.value; setDialog(d => ({ ...d, values: d.values.map((x, j) => (j === i ? v : x)) })) }}
                          />
                        ) : (
                          <input
                            className="dlg-input"
                            autoFocus={i === 0}
                            onFocus={(e) => { if (i === 0) e.target.select() }}
                            value={dialog.values[i]}
                            placeholder={f.placeholder}
                            inputMode={f.inputMode}
                            autoComplete="off"
                            onChange={(e) => { const v = e.target.value; setDialog(d => ({ ...d, values: d.values.map((x, j) => (j === i ? v : x)) })) }}
                          />
                        )}
                      </label>
                    ))}
                    <div className="dlg-actions">
                      {dialog.cancelLabel !== null && <button type="button" className="dlg-btn" onClick={() => closeDialog(dialog.kind === 'confirm' ? false : null)}>{dialog.cancelLabel || 'Cancel'}</button>}
                      <button type="submit" className={dialog.danger ? 'dlg-btn dlg-btn-danger' : 'dlg-btn dlg-btn-primary'} autoFocus={dialog.kind === 'confirm'}>{dialog.confirmLabel || 'OK'}</button>
                    </div>
                  </form>
                </div>
              )}</Presence>
            </div>
          </div>
        </div>
      </div>
    </>
  )
}

const APP_CSS = `
@import url('https://fonts.googleapis.com/css2?family=Caveat:wght@500;600;700&family=Inter:wght@400;450;500;550;600;700&family=Nunito:wght@400;500;600;700;800&family=Patrick+Hand&display=swap');

:root {
  --bg: #f5f6f8;
  --panel: #ffffff;
  --border: rgba(15, 23, 42, 0.08);
  --border-strong: rgba(15, 23, 42, 0.15);
  --text: #14161b;
  --text-muted: rgba(20, 22, 27, 0.66);
  --purple: #6366f1;
  --purple-light: #4f46e5;
  --cyan: #8b5cf6;
  --paper: #ffffff;
  --paper-text: #1b1d22;
  --folder-1: #6366f1;
  --folder-2: #38bdf8;
  --folder-3: #a78bfa;
  --folder-4: #22d3ee;
  --folder-5: #8b5cf6;
  --folder-6: #67e8f9;
  --folder-7: #818cf8;
  --folder-8: #5eead4;

  /* semantic tokens used by the widget layer */
  --accent: #4f46e5;
  --accent-hover: #4338ca;
  --accent-soft: rgba(79, 70, 229, 0.09);
  --accent-soft-strong: rgba(79, 70, 229, 0.16);
  --ring: rgba(99, 102, 241, 0.32);
  --hover: rgba(15, 23, 42, 0.05);
  --pressed: rgba(15, 23, 42, 0.09);
  --field: #f3f4f7;
  --danger: #e5484d;
  --danger-soft: rgba(229, 72, 77, 0.1);
  --success: #15803d;
  --warning: #b45309;
  --menu-bg: #ffffff;
  --glass: rgba(255, 255, 255, 0.88);
  --glass-text: #3b3f4a;
  --bar-bg: #181a21;
  --bar-text: #f3f4f8;
  --shadow-sm: 0 1px 2px rgba(15, 23, 42, 0.06), 0 1px 1px rgba(15, 23, 42, 0.03);
  --shadow-md: 0 6px 16px -2px rgba(15, 23, 42, 0.09), 0 2px 4px rgba(15, 23, 42, 0.05);
  --shadow-lg: 0 16px 40px -8px rgba(15, 23, 42, 0.2), 0 4px 10px rgba(15, 23, 42, 0.07);
  --r-sm: 8px;
  --r-md: 10px;
  --r-lg: 14px;

  --font-app: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', sans-serif;
  --font-ui: var(--font-app);
}

.app-loading {
  display: flex;
  align-items: center;
  justify-content: center;
  height: 100dvh;
  font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
  color: #eef1fb;
  background: #0a1020;
}

/* ============ APP SHELL & LAYOUT SWITCHER ============ */
.shell {
  --safe-top: 0px;
  --vb-bg: #ffffff; --vb-text: #14161b; --vb-muted: rgba(20, 22, 27, 0.62); --vb-border: rgba(15, 23, 42, 0.1);
  --vb-seg: #eef0f5; --vb-accent: #4f46e5; --stage-bg: #e6e8ef; --bezel: #14161b;
  position: relative; display: flex; flex-direction: column; height: 100%; min-height: 0; box-sizing: border-box; padding-top: env(safe-area-inset-top, 0px);
  background: var(--stage-bg); font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}
.shell.theme-dark { --vb-bg: #111729; --vb-text: #e9ecf8; --vb-muted: rgba(205, 212, 240, 0.68); --vb-border: rgba(148, 163, 255, 0.14); --vb-seg: rgba(255, 255, 255, 0.06); --vb-accent: #4558e6; --stage-bg: #060a15; --bezel: #1b2342; }
.shell.theme-plaid { --vb-bg: #121830; --vb-text: #eef1fb; --vb-muted: rgba(222, 229, 255, 0.7); --vb-border: rgba(94, 129, 244, 0.32); --vb-seg: rgba(255, 255, 255, 0.07); --vb-accent: #4558e6; --stage-bg: #140d07; --bezel: #121830; }
.shell.theme-diary { --vb-bg: #fffaf4; --vb-text: #5a3d36; --vb-muted: rgba(90, 61, 54, 0.78); --vb-border: rgba(107, 66, 58, 0.22); --vb-seg: rgba(107, 66, 58, 0.09); --vb-accent: #8f5a4a; --stage-bg: #55423f; --bezel: #3a2a27; font-family: 'Patrick Hand', Georgia, serif; }
.shell.theme-diary .stage { background-image: radial-gradient(circle, rgba(242, 201, 205, 0.4) 2.6px, transparent 2.7px); background-size: 26px 26px; }

.stage { flex: 1; min-height: 0; display: flex; align-items: stretch; justify-content: center; overflow: auto; }
.device { position: relative; flex: 1 1 auto; min-width: 0; height: 100%; contain: layout; overflow: hidden; }
.device.is-desktop { min-width: min(100%, 1000px); }
.shell.is-framed .stage { align-items: center; padding: 16px; box-sizing: border-box; }
.shell.is-framed .device {
  flex: none; width: 390px; max-width: 100%; height: min(844px, 100%); box-sizing: border-box;
  border: 10px solid var(--bezel); border-radius: 44px; overflow: hidden;
  box-shadow: 0 30px 70px -20px rgba(0, 0, 0, 0.55), 0 0 0 1px rgba(255, 255, 255, 0.06);
}

/* ============ DARK THEME ============
   Deep navy backdrop with a calm indigo accent. Flat surfaces, hairline
   borders and soft shadows instead of glow, so the widgets read as crisp
   and modern. Widget colours come from the shared tokens below. */
.app.dark {
  --bg: #0a0f1e;
  --panel: #111729;
  --border: rgba(148, 163, 255, 0.1);
  --border-strong: rgba(148, 163, 255, 0.2);
  --text: #e9ecf8;
  --text-muted: rgba(205, 212, 240, 0.68);
  --purple: #5b6cf2;
  --purple-light: #a5b2ff;
  --cyan: #7aa7ff;
  --paper: #0e1426;
  --paper-text: #e9ecf8;
  --folder-1: #6674f5;
  --folder-2: #5b9dff;
  --folder-3: #a78bfa;
  --folder-4: #38bdf8;
  --folder-5: #8b7cf8;
  --folder-6: #7dd3fc;
  --folder-7: #818cf8;
  --folder-8: #5eead4;
  color-scheme: dark;
  background: radial-gradient(circle at 12% -10%, rgba(91, 108, 242, 0.13), transparent 42%), #0a0f1e;
}

/* tokens shared by the two dark-based themes */
.app.dark,
.app.plaid {
  --accent: #4558e6;
  --accent-hover: #5668ee;
  --accent-soft: rgba(110, 128, 255, 0.14);
  --accent-soft-strong: rgba(110, 128, 255, 0.24);
  --ring: rgba(122, 140, 255, 0.45);
  --hover: rgba(255, 255, 255, 0.06);
  --pressed: rgba(255, 255, 255, 0.1);
  --field: rgba(255, 255, 255, 0.05);
  --danger: #ff7076;
  --danger-soft: rgba(255, 112, 118, 0.14);
  --success: #4ade9f;
  --warning: #fbbf24;
  --menu-bg: #161d35;
  --glass: rgba(12, 17, 33, 0.8);
  --glass-text: #dfe3f5;
  --bar-bg: #1b2342;
  --bar-text: #eef1fb;
  --shadow-sm: 0 1px 2px rgba(0, 0, 0, 0.4);
  --shadow-md: 0 8px 20px -4px rgba(0, 0, 0, 0.5), 0 2px 4px rgba(0, 0, 0, 0.3);
  --shadow-lg: 0 20px 48px -8px rgba(0, 0, 0, 0.65), 0 4px 10px rgba(0, 0, 0, 0.35);
}

.app.dark .home-main { background: transparent; }
.app.dark .note-card-thumb,
.app.plaid .note-card-thumb { background: var(--paper); }
.app.dark .note-card-snippet,
.app.plaid .note-card-snippet { color: rgba(238, 241, 251, 0.66); }

/* ============ DIARY THEME ============ */
.app.diary {
  --bg: #fdf3ec;
  --panel: #fffaf4;
  --border: rgba(107, 66, 58, 0.16);
  --border-strong: rgba(107, 66, 58, 0.32);
  --text: #5a3d36;
  --text-muted: rgba(90, 61, 54, 0.82);
  --purple: #a97c73;
  --purple-light: #6b3f31;
  --cyan: #eeacae;
  --paper: #fffaf4;
  --paper-text: #4a322c;
  --folder-1: #c17767;
  --folder-2: #d99a8c;
  --folder-3: #b98b73;
  --folder-4: #8a9a6b;
  --folder-5: #c9a66b;
  --folder-6: #a97c9b;
  --folder-7: #7ea89f;
  --folder-8: #cf9fae;
  --accent: #8f5a4a;
  --accent-hover: #7a4a3c;
  --accent-soft: rgba(176, 122, 110, 0.16);
  --accent-soft-strong: rgba(176, 122, 110, 0.26);
  --ring: rgba(176, 122, 110, 0.35);
  --hover: rgba(107, 66, 58, 0.08);
  --pressed: rgba(107, 66, 58, 0.14);
  --field: rgba(107, 66, 58, 0.06);
  --danger: #c4524f;
  --danger-soft: rgba(196, 82, 79, 0.12);
  --success: #5f8f5a;
  --warning: #c28a2c;
  --menu-bg: #fffaf4;
  --glass: rgba(255, 250, 244, 0.92);
  --glass-text: #5a3d36;
  --bar-bg: #5a3d36;
  --bar-text: #fdf3ec;
  --shadow-sm: 0 1px 2px rgba(90, 50, 40, 0.12);
  --shadow-md: 0 6px 16px -2px rgba(90, 50, 40, 0.2), 0 2px 4px rgba(90, 50, 40, 0.1);
  --shadow-lg: 0 16px 40px -8px rgba(60, 30, 25, 0.38), 0 4px 10px rgba(60, 30, 25, 0.15);
  --font-hand: 'Caveat', 'Patrick Hand', cursive;
  --font-app: 'Patrick Hand', Georgia, serif;
  --font-ui: 'Patrick Hand', Georgia, serif;
  background-color: #55423f;
  background-image: radial-gradient(circle, rgba(242, 201, 205, 0.4) 2.6px, transparent 2.7px);
  background-size: 26px 26px;
}

.app.diary .home-title,
.app.diary .fab-label,
.app.diary .rail-profile-name,
.app.diary .word-topbar-title {
  font-family: var(--font-hand);
}
.app.diary .home-title { font-size: 34px; font-weight: 700; }
.app.diary .fab-label { font-size: 16px; }
.app.diary .rail-nav-label,
.app.diary .rail-profile-sub,
.app.diary .folder-rename-input,
.app.diary .breadcrumb,
.app.diary .kebab-dropdown button,
.app.diary .card-submenu button,
.app.diary .selection-action,
.app.diary .topbar-btn,
.app.diary .search-bar input {
  font-family: var(--font-hand);
  font-size: 15.5px;
}

.app.diary .home-main {
  background: transparent;
  border: none;
  border-radius: 0;
  padding: 18px 22px 22px;
}

.app.diary .home-title,
.app.diary .breadcrumb,
.app.diary .sort-label,
.app.diary .sort-dir,
.app.diary .sort-divider,
.app.diary .empty-state {
  color: #fdf3ec;
}
.app.diary .breadcrumb-current,
.app.diary .sort-label:hover,
.app.diary .sort-dir:hover,
.app.diary .breadcrumb-link:hover { color: #ffffff; }
.app.diary .breadcrumb-link { color: rgba(253, 243, 236, 0.75); }
.app.diary .note-card-caption { color: #fdf3ec; font-family: var(--font-hand); font-size: 16px; }
.app.diary .note-card-date { color: rgba(253, 243, 236, 0.62); font-family: var(--font-hand); font-size: 13px; }
.app.diary .note-card-snippet { color: #5a3d36; font-family: var(--font-hand); font-size: 13.5px; line-height: 1.5; }

.app.diary .note-card-thumb {
  position: relative;
  background:
    linear-gradient(#fffaf4 0 0) padding-box,
    repeating-linear-gradient(
      to bottom,
      transparent 0,
      transparent 22px,
      rgba(169, 124, 115, 0.18) 22px,
      rgba(169, 124, 115, 0.18) 23px
    );
  background-color: #fffaf4;
  border: 1px solid rgba(107, 66, 58, 0.18);
  border-radius: 3px 14px 14px 3px;
  box-shadow: 0 8px 16px rgba(60, 35, 30, 0.22);
  transform: rotate(var(--tilt, -1.4deg));
  transition: transform 0.15s ease, border-color 0.15s ease, box-shadow 0.15s ease;
}
.app.diary .card-grid .swipe-wrap:nth-child(3n) .note-card { --tilt: 1.6deg; }
.app.diary .card-grid .swipe-wrap:nth-child(3n+1) .note-card { --tilt: -1.8deg; }
.app.diary .card-grid .swipe-wrap:nth-child(3n+2) .note-card { --tilt: 0.8deg; }
.app.diary .note-card:hover .note-card-thumb,
.app.diary .note-card.selected .note-card-thumb {
  transform: rotate(0deg) scale(1.02);
  box-shadow: 0 12px 22px rgba(60, 35, 30, 0.3);
}
.app.diary .note-card-thumb::before {
  content: '';
  position: absolute;
  top: -7px;
  left: 50%;
  width: 40px;
  height: 18px;
  transform: translateX(-50%) rotate(-3deg);
  background: rgba(253, 243, 236, 0.8);
  border: 1px solid rgba(90, 61, 54, 0.12);
  box-shadow: 0 2px 4px rgba(60, 35, 30, 0.18);
  z-index: 2;
  pointer-events: none;
}
.app.diary .card-grid.list .note-card-thumb { transform: none; }
.app.diary .card-grid.list .note-card-thumb::before { display: none; }

.app.diary .canvas-title { font-family: var(--font-hand); font-size: 38px; }
.app.diary .canvas-status { font-family: var(--font-hand); font-size: 15px; }
.app.diary .empty-state { font-family: var(--font-hand); font-size: 17px; }

/* page-meta and canvas-status sit on the dark dotted backdrop (not the
   cream page), so they need light text instead of the muted brown used
   everywhere else in this theme */
.app.diary .page-meta,
.app.diary .canvas-status,
.app.diary .canvas-status-btn,
.app.diary .zoom-btn,
.app.diary .zoom-label,
.app.diary .new-page-btn {
  color: rgba(253, 243, 236, 0.8);
}
.app.diary .canvas-status-sep { background: rgba(253, 243, 236, 0.3); }
.app.diary .canvas-status-btn:hover,
.app.diary .zoom-btn:hover {
  background: rgba(238, 172, 174, 0.22);
  color: #fdf3ec;
}
.app.diary .canvas-status-btn.active {
  background: rgba(238, 172, 174, 0.32);
  color: #fdf3ec;
}
.app.diary .new-page-btn {
  border-color: rgba(253, 243, 236, 0.35);
}
.app.diary .new-page-btn:hover {
  color: #fdf3ec;
  border-color: rgba(238, 172, 174, 0.6);
  background: rgba(169, 124, 115, 0.22);
}
.app.diary .page-remove-btn { color: rgba(253, 243, 236, 0.65); }
.app.diary .page-remove-btn:hover { color: #ff9a9a; background: rgba(239, 68, 68, 0.2); }

.app.diary .editor-layout {
  background-color: #55423f;
  background-image: radial-gradient(circle, rgba(242, 201, 205, 0.4) 2.6px, transparent 2.7px);
  background-size: 26px 26px;
}

.app.diary .canvas { background: transparent; }

.app.diary .canvas-page {
  position: relative;
  background: var(--paper);
  border: 1px solid var(--border);
  border-radius: 4px 26px 26px 4px;
  padding: 40px 44px 40px 76px;
  box-shadow: 0 14px 34px rgba(60, 35, 30, 0.28);
}

.app.diary .canvas-page::before {
  content: '';
  position: absolute;
  top: 0;
  bottom: 0;
  left: 28px;
  width: 12px;
  background-image: radial-gradient(circle, rgba(90, 61, 54, 0.35) 5px, transparent 5.4px);
  background-size: 12px 34px;
  background-position: 0 18px;
  background-repeat: repeat-y;
}

.app.diary .canvas-page::after {
  content: '';
  position: absolute;
  top: 0;
  bottom: 0;
  left: 54px;
  width: 1px;
  background: var(--border-strong);
}

.diary-photo-wrap {
  position: absolute;
  top: -14px;
  right: 22px;
  z-index: 4;
}

.diary-photo {
  position: relative;
  display: block;
  border: none;
  padding: 0;
  background: none;
  cursor: pointer;
  transform: rotate(6deg);
  transition: transform 0.15s ease;
}
.diary-photo:hover { transform: rotate(6deg) scale(1.03); }

.diary-photo img {
  display: block;
  width: 92px;
  height: 92px;
  object-fit: cover;
  border-radius: 6px;
  box-shadow: 0 10px 20px rgba(60, 35, 30, 0.35);
}

.diary-photo-tape {
  position: absolute;
  top: -12px;
  left: 50%;
  width: 46px;
  height: 22px;
  transform: translateX(-50%) rotate(-4deg);
  background: rgba(253, 243, 236, 0.75);
  border: 1px solid rgba(90, 61, 54, 0.12);
  box-shadow: 0 2px 4px rgba(60, 35, 30, 0.15);
  z-index: 5;
}

.diary-photo-menu {
  position: absolute;
  top: 100px;
  right: 0;
  display: flex;
  gap: 8px;
  padding: 8px;
  background: var(--panel);
  border: 1px solid var(--border-strong);
  border-radius: 12px;
  box-shadow: 0 10px 24px rgba(0,0,0,0.3);
  z-index: 6;
}

.diary-photo-option {
  border: 2px solid transparent;
  border-radius: 8px;
  padding: 0;
  cursor: pointer;
  overflow: hidden;
  width: 48px;
  height: 48px;
  background: none;
}
.diary-photo-option img { width: 100%; height: 100%; object-fit: cover; display: block; }
.diary-photo-option.on { border-color: var(--purple); }
.diary-photo-option:hover { border-color: var(--purple-light); }

.app.diary .rail,
.app.diary .word-topbar,
.app.diary .word-ribbon {
  background: var(--panel);
}

.app.diary .rail::before {
  content: '';
  position: absolute;
  top: -6px;
  right: 26px;
  width: 14px;
  height: 34px;
  background: linear-gradient(180deg, #a97c73, #c2948a);
  clip-path: polygon(0 0, 100% 0, 100% 100%, 50% 78%, 0 100%);
  box-shadow: 0 3px 6px rgba(60, 35, 30, 0.25);
  z-index: 5;
}

.app.diary .theme-toggle,
.app.diary .rail-nav-item.active,
.app.diary .folder-add-btn,
.app.diary .topbar-btn.active {
  background: rgba(169, 124, 115, 0.16);
}
.app.diary .theme-toggle:hover,
.app.diary .rail-edge-toggle:hover,
.app.diary .folder-add-btn:hover,
.app.diary .note-card-select:hover,
.app.diary .ribbon-btn:active {
  background: rgba(169, 124, 115, 0.26);
}
.app.diary .rail-edge-toggle:hover,
.app.diary .topbar-btn.active,
.app.diary .note-card-select:hover {
  border-color: rgba(169, 124, 115, 0.45);
}
.app.diary .rail-profile:hover,
.app.diary .rail-nav-item:hover,
.app.diary .folder-row-actions button:hover {
  background: rgba(169, 124, 115, 0.12);
}
.app.diary .rail-profile:hover { border-color: rgba(169, 124, 115, 0.3); }
.app.diary .folder-row-actions button:hover { color: var(--text); }
.app.diary .topbar-btn.primary {
  box-shadow: 0 8px 22px rgba(169, 124, 115, 0.45);
}
.app.diary .fab-new-note {
  background: rgba(90, 61, 54, 0.45);
  border-color: rgba(238, 172, 174, 0.6);
  color: #fdf3ec;
  box-shadow: 0 8px 22px rgba(60, 35, 30, 0.35);
}
.app.diary .fab-new-note:hover { background: rgba(90, 61, 54, 0.6); }
.app.diary .word-ribbon-tab.active {
  color: #7a4c40;
  border-bottom-color: #a97c73;
}
.app.diary .word-ribbon-tab-file {
  background: var(--accent);
}
.app.diary .word-ribbon-tab-file:hover { background: var(--accent-hover); }
.app.diary .word-share-btn,
.app.diary .word-topbar-avatar {
  background: var(--accent);
}
.app.diary .style-swatch-preview { color: var(--purple-light); }
.app.diary .style-swatch:hover { border-color: #c2948a; }
.app.diary .kebab-dropdown,
.app.diary .card-submenu {
  background: var(--panel);
  color: var(--text);
  border-color: var(--border-strong);
}
.app.diary .kebab-dropdown button:hover,
.app.diary .card-submenu button:hover {
  background: rgba(169, 124, 115, 0.14);
}
.app.diary .selection-topbar {
  background: #4a322c;
}
.app.diary .selection-action:hover { color: #f2c9cd; }

/* ============ PLAID THEME ============ */
.app.plaid {
  --bg: #1b120a;
  --panel: rgba(17, 23, 46, 0.6);
  --border: rgba(94, 129, 244, 0.32);
  --border-strong: rgba(94, 129, 244, 0.55);
  --text: #eef1fb;
  --text-muted: rgba(222, 229, 255, 0.7);
  --purple: #4a63e7;
  --purple-light: #a9b8ff;
  --cyan: #7c98ff;
  --paper: #07090f;
  --paper-text: #eef1fb;
  --folder-1: #3b5bdb;
  --folder-2: #5473e8;
  --folder-3: #7c98ff;
  --folder-4: #4d6fe0;
  --folder-5: #6e8ef2;
  --folder-6: #8aa4ff;
  --folder-7: #2f4bc4;
  --folder-8: #9db3ff;
  color-scheme: dark;
  background-color: #1b120a;
  background-image:
    repeating-linear-gradient(90deg, rgba(255, 197, 138, 0.09) 0px, rgba(255, 197, 138, 0.09) 3px, transparent 3px, transparent 44px),
    repeating-linear-gradient(0deg, rgba(255, 197, 138, 0.09) 0px, rgba(255, 197, 138, 0.09) 3px, transparent 3px, transparent 44px),
    repeating-linear-gradient(90deg, rgba(107, 62, 26, 0.55) 0px, rgba(107, 62, 26, 0.55) 42px, rgba(46, 26, 12, 0.55) 42px, rgba(46, 26, 12, 0.55) 84px),
    repeating-linear-gradient(45deg, rgba(0, 0, 0, 0.16) 0px, rgba(0, 0, 0, 0.16) 1px, transparent 1px, transparent 5px);
}

.app.plaid .rail,
.app.plaid .word-topbar,
.app.plaid .word-ribbon {
  background: var(--panel);
  backdrop-filter: blur(10px);
  -webkit-backdrop-filter: blur(10px);
}

.app.plaid .rail { border-color: var(--border-strong); }

.app.plaid .home-main,
.app.plaid .canvas { background: transparent; }

.app.plaid .editor-layout {
  background-color: #1b120a;
  background-image:
    repeating-linear-gradient(90deg, rgba(255, 197, 138, 0.09) 0px, rgba(255, 197, 138, 0.09) 3px, transparent 3px, transparent 44px),
    repeating-linear-gradient(0deg, rgba(255, 197, 138, 0.09) 0px, rgba(255, 197, 138, 0.09) 3px, transparent 3px, transparent 44px),
    repeating-linear-gradient(90deg, rgba(107, 62, 26, 0.55) 0px, rgba(107, 62, 26, 0.55) 42px, rgba(46, 26, 12, 0.55) 42px, rgba(46, 26, 12, 0.55) 84px),
    repeating-linear-gradient(45deg, rgba(0, 0, 0, 0.16) 0px, rgba(0, 0, 0, 0.16) 1px, transparent 1px, transparent 5px);
}

.app.plaid .kebab-dropdown,
.app.plaid .card-submenu { background: var(--menu-bg); }

* { box-sizing: border-box; }
html, body { margin: 0; background: #ffffff; }
body { color: var(--text); }
html:has(.app.dark), body:has(.app.dark) { background: #0a0f1e; }

.app {
  display: flex;
  flex-direction: column;
  height: 100%;
  font-family: var(--font-app);
  background: var(--bg);
}

.home-layout { display: flex; flex: 1; min-height: 0; padding: 16px; gap: 16px; }

.rail {
  width: 220px;
  flex-shrink: 0;
  position: relative;
  display: flex;
  flex-direction: column;
  padding: 18px 12px;
  background: var(--panel);
  border: 1px solid var(--border);
  border-radius: 24px;
  overflow: visible;
  box-shadow: 0 2px 10px rgba(0,0,0,0.05);
  transition: width 0.18s ease;
}

.rail-scroll {
  display: flex;
  flex-direction: column;
  gap: 4px;
  min-height: 0;
  flex: 1;
  overflow-y: auto;
}

.rail.collapsed { width: 64px; }
.rail.collapsed .rail-nav-label,
.rail.collapsed .rail-nav-count,
.rail.collapsed .rail-nav-caret { display: none; }
.rail.collapsed .rail-nav-item { justify-content: center; padding: 0; }
.rail.collapsed .folder-item { display: none; }

.theme-toggle {
  background: rgba(100,108,255,0.08);
  margin-bottom: 4px;
}
.theme-toggle:hover { background: rgba(100,108,255,0.16); }
.theme-toggle .rail-nav-icon { color: var(--purple-light); font-size: 13px; }

.rail-profile-wrap { position: relative; width: 100%; margin-bottom: 10px; }

.rail-profile {
  display: flex;
  align-items: center;
  gap: 10px;
  width: 100%;
  padding: 8px;
  border: 1px solid transparent;
  border-radius: 14px;
  background: transparent;
  cursor: pointer;
  font-family: inherit;
  text-align: left;
}

.rail-profile:hover { background: rgba(120,120,120,0.1); border-color: var(--border); }

.rail-avatar {
  width: 32px;
  height: 32px;
  flex-shrink: 0;
  border-radius: 50%;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 12px;
  font-weight: 700;
  color: #fff;
  background: linear-gradient(135deg, var(--purple), var(--cyan));
  box-shadow: 0 0 0 2px var(--panel), 0 0 0 3px var(--border-strong);
}

.rail-profile-info {
  flex: 1;
  min-width: 0;
  display: flex;
  flex-direction: column;
  line-height: 1.25;
}

.rail-profile-name {
  font-size: 13px;
  font-weight: 600;
  color: var(--text);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.rail-profile-sub {
  font-size: 11px;
  color: var(--text-muted);
}

.rail-profile-caret { font-size: 11px; color: var(--text-muted); flex-shrink: 0; }

.rail.collapsed .rail-profile-info,
.rail.collapsed .rail-profile-caret { display: none; }
.rail.collapsed .rail-profile { justify-content: center; padding: 6px; }

.rail-profile-dropdown {
  top: 48px;
  left: 0;
  right: auto;
  width: 100%;
  min-width: 0;
}

.rail-nav {
  width: 100%;
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.rail-nav-item {
  display: flex;
  align-items: center;
  gap: 11px;
  width: 100%;
  height: 36px;
  padding: 0 10px;
  border: none;
  border-radius: 10px;
  background: transparent;
  color: var(--text);
  font-size: 13px;
  text-align: left;
  cursor: pointer;
  font-family: inherit;
  transition: background 0.12s ease, color 0.12s ease;
}

.rail-nav-item:hover { background: rgba(120,120,120,0.1); }
.rail-nav-item.active { background: rgba(100,108,255,0.16); color: var(--purple-light); }

.rail-nav-icon {
  width: 18px;
  flex-shrink: 0;
  text-align: center;
  font-size: 14px;
  color: var(--text-muted);
  display: flex;
  align-items: center;
  justify-content: center;
}

.rail-nav-item.active .rail-nav-icon { color: var(--purple-light); }

.rail-nav-label {
  flex: 1;
  min-width: 0;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.rail-nav-count {
  font-size: 12px;
  color: var(--text-muted);
  font-family: var(--font-ui);
  flex-shrink: 0;
}

.rail-nav-caret {
  font-size: 11px;
  color: var(--text-muted);
  flex-shrink: 0;
  width: 12px;
  text-align: center;
}

.rail-nav-divider {
  height: 1px;
  background: var(--border);
  margin: 8px 6px;
}

.folder-item { padding-left: 14px; height: 32px; position: relative; }
.folder-item .rail-nav-label { font-size: 12.5px; }

.folder-row-actions {
  display: none;
  align-items: center;
  gap: 2px;
  flex-shrink: 0;
}

.folder-item:hover .folder-row-actions { display: flex; }
.folder-item:hover .rail-nav-count { display: none; }

.folder-row-actions button {
  width: 20px;
  height: 20px;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--text-muted);
  font-size: 11px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
}
.folder-row-actions button:hover { background: rgba(120,120,120,0.18); color: var(--text); }

.folder-item-editing { cursor: default; }
.folder-rename-input {
  flex: 1;
  min-width: 0;
  border: 1px solid var(--purple-light);
  border-radius: 6px;
  background: var(--bg);
  color: var(--text);
  font-size: 12.5px;
  padding: 3px 6px;
  outline: none;
  font-family: inherit;
}

.folders-header {
  display: flex;
  align-items: center;
  cursor: pointer;
}

.folder-add-btn {
  width: 18px;
  height: 18px;
  border: none;
  border-radius: 6px;
  background: rgba(100,108,255,0.16);
  color: var(--purple-light);
  font-size: 13px;
  line-height: 1;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
  margin-right: 4px;
}
.folder-add-btn:hover { background: rgba(100,108,255,0.28); }
.rail.collapsed .folder-add-btn { display: none; }

.rail-edge-toggle {
  position: absolute;
  top: 50%;
  right: -13px;
  transform: translateY(-50%);
  width: 26px;
  height: 26px;
  border: 1px solid var(--border-strong);
  border-radius: 50%;
  background: var(--panel);
  color: var(--text-muted);
  cursor: pointer;
  font-size: 13px;
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 6;
  box-shadow: 0 2px 6px rgba(0,0,0,0.15);
}
.rail-edge-toggle:hover { color: var(--text); background: rgba(100,108,255,0.16); border-color: rgba(100,108,255,0.4); }
.rail-edge-toggle.collapsed { right: -13px; }

.home-main {
  position: relative;
  flex: 1;
  min-width: 0;
  display: flex;
  flex-direction: column;
  padding: 8px 20px 20px;
  overflow-y: auto;
}

.fab-new-note {
  position: fixed;
  bottom: 88px;
  right: 18px;
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 13px 22px;
  border: 1px solid rgba(100,108,255,0.5);
  border-radius: 26px;
  background: rgba(100,108,255,0.22);
  backdrop-filter: blur(14px);
  -webkit-backdrop-filter: blur(14px);
  color: var(--purple-light);
  font-size: 14px;
  font-weight: 600;
  cursor: pointer;
  box-shadow: 0 8px 22px rgba(100,108,255,0.22);
  z-index: 15;
  transition: filter 0.12s ease, transform 0.12s ease, background 0.12s ease;
}
.fab-new-note:hover { background: rgba(100,108,255,0.32); transform: translateY(-1px); }
.fab-icon { font-size: 14px; display: flex; align-items: center; }

.home-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
  margin-bottom: 10px;
}

.home-title {
  font-size: 28px;
  font-weight: 700;
  margin: 0;
  flex-shrink: 0;
  color: var(--text);
}

.home-header-actions {
  display: flex;
  align-items: center;
  gap: 10px;
  flex-wrap: wrap;
}

.topbar-btn {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 8px 14px;
  border: 1px solid var(--border-strong);
  border-radius: 18px;
  background: var(--panel);
  color: var(--text);
  font-size: 13px;
  cursor: pointer;
  white-space: nowrap;
  transition: background 0.12s ease;
}

.topbar-btn:hover { background: rgba(120,120,120,0.12); }
.topbar-btn.active { background: rgba(100,108,255,0.16); border-color: rgba(100,108,255,0.4); color: var(--purple-light); }
.topbar-btn.primary {
  background: linear-gradient(135deg, var(--purple), var(--cyan));
  border-color: transparent;
  color: #fff;
  font-weight: 600;
  box-shadow: 0 4px 14px rgba(100,108,255,0.35);
}

.topbar-icon { font-size: 13px; display: flex; align-items: center; }

.search-bar {
  display: flex;
  align-items: center;
  gap: 8px;
  min-width: 200px;
  padding: 8px 14px;
  border: 1px solid var(--border-strong);
  border-radius: 18px;
  background: var(--panel);
}

.search-bar input {
  flex: 1;
  border: none;
  outline: none;
  background: transparent;
  color: var(--text);
  font-size: 13px;
}

.search-icon { color: var(--text-muted); display: flex; align-items: center; }

.kebab-wrap { position: relative; }
.kebab-btn {
  width: 34px;
  height: 34px;
  border: 1px solid var(--border-strong);
  border-radius: 50%;
  background: var(--panel);
  color: var(--text);
  font-size: 16px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
}
.kebab-btn:hover { background: rgba(120,120,120,0.12); }

.kebab-dropdown {
  position: absolute;
  top: 42px;
  right: 0;
  z-index: 20;
  min-width: 190px;
  background: var(--panel);
  border: 1px solid var(--border-strong);
  border-radius: 10px;
  box-shadow: 0 8px 20px rgba(0,0,0,0.3);
  overflow: hidden;
}

.kebab-dropdown button {
  display: block;
  width: 100%;
  text-align: left;
  padding: 10px 14px;
  border: none;
  background: transparent;
  color: var(--text);
  font-size: 13px;
  cursor: pointer;
}
.kebab-dropdown button:hover { background: rgba(120,120,120,0.12); }
.kebab-dropdown button.danger { color: #ef4444; }
.kebab-divider { height: 1px; background: var(--border); margin: 4px 0; }

.breadcrumb {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 13px;
  color: var(--text-muted);
  margin-bottom: 18px;
}

.breadcrumb-icon { display: flex; align-items: center; }

.breadcrumb-link {
  border: none;
  background: none;
  color: var(--text-muted);
  font-size: 13px;
  cursor: pointer;
  padding: 0;
  font-family: inherit;
}
.breadcrumb-link:hover { color: var(--text); text-decoration: underline; }

.breadcrumb-sep { color: var(--text-muted); }
.breadcrumb-current { color: var(--text); }

.sort-header {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 10px;
  margin-bottom: 14px;
}

.sort-label {
  border: none;
  background: none;
  color: var(--text-muted);
  font-size: 12.5px;
  font-family: var(--font-ui);
  cursor: pointer;
  padding: 0;
}
.sort-label:hover { color: var(--text); }

.sort-divider { color: var(--border-strong); }

.sort-dir {
  border: none;
  background: none;
  color: var(--text-muted);
  font-size: 13px;
  cursor: pointer;
  padding: 0 2px;
}
.sort-dir:hover { color: var(--text); }

.empty-state {
  padding: 60px 0;
  text-align: center;
  color: var(--text-muted);
  font-size: 14px;
}

.card-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(190px, 1fr));
  gap: 22px;
}

.card-grid.list {
  grid-template-columns: 1fr;
  gap: 8px;
}

.note-card {
  position: relative;
  display: flex;
  flex-direction: column;
  gap: 6px;
  cursor: pointer;
}

.card-grid.list .note-card {
  flex-direction: row;
  align-items: center;
  gap: 12px;
  padding: 8px 12px;
  border-radius: 10px;
}

.card-grid.list .note-card:hover { background: rgba(120,120,120,0.08); }
.card-grid.list .note-card-thumb { width: 56px; aspect-ratio: 1; flex-shrink: 0; }
.card-grid.list .note-card-date { display: none; }

.note-card-thumb {
  width: 100%;
  aspect-ratio: 4 / 3;
  border-radius: 14px;
  border: 1px solid var(--border-strong);
  background: var(--panel);
  overflow: hidden;
  padding: 10px;
  box-shadow: 0 1px 3px rgba(0,0,0,0.04);
  transition: border-color 0.15s ease, box-shadow 0.15s ease;
}

.note-card-snippet {
  display: -webkit-box;
  -webkit-line-clamp: 5;
  -webkit-box-orient: vertical;
  overflow: hidden;
  font-size: 11.5px;
  line-height: 1.4;
  color: var(--text-muted);
}

.note-card:hover .note-card-thumb,
.note-card.selected .note-card-thumb {
  border-color: var(--note-accent, var(--purple));
  box-shadow: 0 0 0 1px var(--note-accent, var(--purple));
}

.note-card-caption {
  font-size: 13px;
  color: var(--text);
  display: flex;
  align-items: center;
  gap: 5px;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.caption-star { color: #fbbf24; font-size: 11px; display: flex; align-items: center; }

.note-card-date {
  font-size: 11px;
  color: var(--text-muted);
  font-family: var(--font-ui);
}

.card-grid.list .note-card-caption,
.card-grid.list .note-card-date { text-align: left; }
.card-grid.list .note-card-caption { flex: 1; }

.note-card-star, .note-card-restore {
  position: absolute;
  top: 8px;
  left: 8px;
  width: 26px;
  height: 26px;
  border: none;
  border-radius: 50%;
  background: rgba(0,0,0,0.35);
  color: rgba(255,255,255,0.6);
  font-size: 14px;
  cursor: pointer;
  opacity: 0;
  transition: opacity 0.12s ease;
  z-index: 2;
  display: flex;
  align-items: center;
  justify-content: center;
}

.note-card:hover .note-card-star,
.note-card-star.on,
.note-card:hover .note-card-restore { opacity: 1; }
.note-card-star.on { color: #fbbf24; }

.note-card-delete {
  position: absolute;
  top: 8px;
  right: 8px;
  width: 26px;
  height: 26px;
  border: none;
  border-radius: 50%;
  background: rgba(0,0,0,0.35);
  color: rgba(255,255,255,0.75);
  font-size: 12px;
  cursor: pointer;
  opacity: 0;
  transition: opacity 0.12s ease;
  z-index: 2;
}
.note-card:hover .note-card-delete { opacity: 1; }
.note-card-delete:hover { background: #ef4444; color: #fff; }

.note-card-select {
  position: absolute;
  top: 8px;
  right: 8px;
  z-index: 3;
  width: 26px;
  height: 26px;
  border: 2px solid rgba(255,255,255,0.55);
  border-radius: 50%;
  background: rgba(0,0,0,0.3);
  cursor: pointer;
  opacity: 0;
  transition: opacity 0.12s ease, border-color 0.12s ease, background 0.12s ease;
  display: flex;
  align-items: center;
  justify-content: center;
}
.note-card:hover .note-card-select { opacity: 1; }
.note-card-select:hover { border-color: var(--purple-light); background: rgba(100,108,255,0.25); }
.note-card-select-dot { width: 8px; height: 8px; border-radius: 50%; background: transparent; }

.card-submenu {
  position: absolute;
  top: 0;
  right: 100%;
  margin-right: 4px;
  min-width: 170px;
  max-height: 220px;
  overflow-y: auto;
  background: var(--panel);
  border: 1px solid var(--border-strong);
  border-radius: 10px;
  box-shadow: 0 10px 24px rgba(0,0,0,0.35);
  padding: 4px;
}

.card-submenu button {
  display: flex;
  align-items: center;
  gap: 8px;
  width: 100%;
  text-align: left;
  padding: 8px 10px;
  border: none;
  border-radius: 7px;
  background: transparent;
  color: var(--text);
  font-size: 12.5px;
  cursor: pointer;
}
.card-submenu button:hover { background: rgba(120,120,120,0.14); }
.card-submenu button:disabled { opacity: 0.4; cursor: default; }
.card-submenu button:disabled:hover { background: transparent; }

.card-submenu-dot {
  width: 8px;
  height: 8px;
  border-radius: 50%;
  flex-shrink: 0;
  box-shadow: 0 0 0 2px var(--panel);
}

.toast {
  position: fixed;
  bottom: 150px;
  right: 20px;
  padding: 10px 16px;
  border-radius: 12px;
  background: var(--text);
  color: var(--bg);
  font-size: 12.5px;
  box-shadow: 0 8px 20px rgba(0,0,0,0.3);
  z-index: 20;
  animation: toast-in 0.15s ease;
}
@keyframes toast-in {
  from { opacity: 0; transform: translateY(6px); }
  to { opacity: 1; transform: translateY(0); }
}

.select-check {
  position: absolute;
  top: 8px;
  left: 8px;
  width: 22px;
  height: 22px;
  border-radius: 50%;
  border: 2px solid var(--border-strong);
  background: var(--panel);
  color: #fff;
  font-size: 12px;
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 2;
}

.select-check.on { background: var(--purple); border-color: var(--purple); }

.selection-topbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  margin-bottom: 10px;
  padding: 10px 18px;
  border-radius: 20px;
  background: #0b0b0f;
  color: #f4f4f6;
  flex-wrap: wrap;
}

.app:not(.dark) .selection-topbar { background: #1a1a1f; }

.selection-cancel {
  display: flex;
  align-items: center;
  gap: 8px;
  border: none;
  background: transparent;
  color: #f4f4f6;
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  padding: 6px 4px;
  flex-shrink: 0;
}
.selection-cancel:hover { opacity: 0.8; }

.selection-topbar-actions {
  display: flex;
  align-items: center;
  gap: 26px;
  flex-wrap: wrap;
  margin-left: auto;
}

.selection-action-wrap { position: relative; display: flex; }

.selection-action {
  display: flex;
  align-items: center;
  gap: 7px;
  border: none;
  background: transparent;
  color: #f4f4f6;
  font-size: 13.5px;
  cursor: pointer;
  padding: 6px 2px;
  white-space: nowrap;
}
.selection-action:hover { color: var(--cyan); }
.selection-action:disabled { opacity: 0.35; cursor: not-allowed; }
.selection-action:disabled:hover { color: #f4f4f6; }
.selection-action.danger:hover { color: #ff6b6b; }
.selection-action-icon { font-size: 14px; display: flex; align-items: center; }
.selection-action.select-all .selection-action-icon { font-size: 12px; }
.selection-action.select-all.on { color: var(--purple-light); }
.selection-action.select-all.on:hover { color: var(--cyan); }

.selection-move-menu {
  top: 32px;
  left: 0;
  right: auto;
}

.new-page-row {
  width: 100%;
  max-width: 800px;
  display: flex;
  justify-content: center;
  margin-top: 18px;
}

.new-page-btn {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 9px 18px;
  border: 1px dashed var(--border-strong);
  border-radius: 20px;
  background: transparent;
  color: var(--text-muted);
  font-size: 13px;
  font-family: inherit;
  cursor: pointer;
}
.new-page-btn:hover { color: var(--text); border-color: var(--purple-light); background: rgba(100,108,255,0.08); }

.caption-lock { font-size: 10px; display: flex; align-items: center; }

.editor-layout { display: flex; flex-direction: column; flex: 1; min-height: 0; background: var(--bg); }

.word-topbar {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 7px 14px;
  background: var(--panel);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.word-topbar-left { display: flex; align-items: center; gap: 2px; flex-shrink: 0; }

.word-topbar-divider { width: 1px; height: 18px; background: var(--border-strong); margin: 0 4px; }

.word-icon-btn {
  width: 28px;
  height: 28px;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--text);
  font-size: 14px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
}
.word-icon-btn:hover { background: rgba(120,120,120,0.14); }

.word-return-btn {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  height: 28px;
  padding: 0 10px;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--text);
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  font-family: inherit;
  white-space: nowrap;
}
.word-return-btn:hover { background: rgba(120,120,120,0.14); }

.word-topbar-title {
  flex: 1;
  min-width: 0;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 8px;
  font-size: 13px;
  font-weight: 600;
  color: var(--text);
  white-space: nowrap;
  overflow: hidden;
}
.word-topbar-title > span:first-child { overflow: hidden; text-overflow: ellipsis; }
.word-topbar-app { color: var(--text-muted); font-weight: 400; flex-shrink: 0; }

.word-topbar-right { display: flex; align-items: center; gap: 10px; flex-shrink: 0; }

.word-topbar-user {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  color: var(--text-muted);
  white-space: nowrap;
}

.word-topbar-avatar {
  width: 22px;
  height: 22px;
  border-radius: 50%;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 10px;
  font-weight: 700;
  color: #fff;
  background: linear-gradient(135deg, var(--purple), var(--cyan));
  flex-shrink: 0;
}

.word-share-btn {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 14px;
  border: none;
  border-radius: 16px;
  background: linear-gradient(135deg, var(--purple), var(--cyan));
  color: #fff;
  font-size: 12.5px;
  font-weight: 600;
  cursor: pointer;
  white-space: nowrap;
}
.word-share-btn:hover { filter: brightness(1.08); }

.menubar-lock-badge {
  flex-shrink: 0;
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 3px 9px;
  border: none;
  border-radius: 12px;
  background: rgba(239,68,68,0.14);
  color: #ef4444;
  font-size: 11px;
  font-weight: 600;
  cursor: pointer;
}
.menubar-lock-badge:hover { background: rgba(239,68,68,0.22); }

.canvas-title:disabled { color: var(--text); opacity: 0.85; cursor: not-allowed; }
.canvas-input[contenteditable="false"] { opacity: 0.85; cursor: not-allowed; }

.word-ribbon {
  background: var(--panel);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.word-ribbon-tabs {
  display: flex;
  align-items: center;
  gap: 2px;
  padding: 0 10px;
  overflow-x: auto;
}

.word-ribbon-tab {
  padding: 8px 12px 7px;
  border: none;
  border-bottom: 2px solid transparent;
  background: transparent;
  color: var(--text-muted);
  font-size: 12.5px;
  cursor: pointer;
  white-space: nowrap;
  flex-shrink: 0;
}
.word-ribbon-tab:hover { color: var(--text); }
.word-ribbon-tab.active {
  color: var(--purple-light);
  font-weight: 700;
  border-bottom-color: var(--purple-light);
}
.word-ribbon-tab-file {
  color: #fff;
  background: var(--purple);
  border-radius: 4px 4px 0 0;
  font-weight: 600;
}
.word-ribbon-tab-file:hover { background: var(--purple-light); color: #fff; }
.word-ribbon-tab-file.active { border-bottom-color: transparent; }

.ribbon-collapse-toggle {
  margin-left: auto;
  width: 26px;
  height: 26px;
  flex-shrink: 0;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--text-muted);
  font-size: 12px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
}
.ribbon-collapse-toggle:hover {
  background: rgba(120,120,120,0.14);
  color: var(--text);
}

.word-ribbon-body {
  display: flex;
  align-items: stretch;
  gap: 0;
  padding: 6px 10px;
  overflow-x: auto;
  min-height: 74px;
}

.ribbon-group {
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  gap: 4px;
  padding: 2px 12px;
  border-right: 1px solid var(--border);
  flex-shrink: 0;
}
.ribbon-group:last-child { border-right: none; }
.ribbon-group-wide { min-width: 0; }

.ribbon-group-content { display: flex; align-items: center; gap: 3px; flex: 1; }
.ribbon-group-content-flow { flex-wrap: wrap; max-width: 260px; }
.ribbon-group-stacked { flex-direction: column; align-items: flex-start; gap: 3px; }

.ribbon-row { display: flex; align-items: center; gap: 3px; }

.ribbon-group-label {
  text-align: center;
  font-size: 10.5px;
  color: var(--text-muted);
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
}

.ribbon-launcher {
  width: 12px;
  height: 12px;
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 9px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
}
.ribbon-launcher:hover { color: var(--purple-light); }
.ribbon-launcher-tall { width: 16px; height: 100%; align-self: center; }

.ribbon-btn {
  min-width: 26px;
  height: 26px;
  padding: 0 6px;
  border-radius: 4px;
  border: 1px solid transparent;
  background: transparent;
  color: var(--text);
  font-size: 12.5px;
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
}
.ribbon-btn:hover { background: rgba(120,120,120,0.14); border-color: var(--border-strong); }
.ribbon-btn:active { background: rgba(100,108,255,0.2); }

.ribbon-btn-labeled {
  height: 30px;
  padding: 0 10px;
  font-size: 12px;
  gap: 6px;
}

.ribbon-btn-row { width: 100%; justify-content: flex-start; height: 24px; font-size: 12px; }

.ribbon-btn-big {
  width: 54px;
  height: 100%;
  flex-direction: column;
  gap: 2px;
  font-size: 11px;
  padding: 4px 2px;
}

.ribbon-clipboard { align-items: stretch; gap: 6px; }
.ribbon-clipboard-mini { display: flex; flex-direction: column; gap: 2px; justify-content: center; }

.ribbon-editing { min-width: 78px; }

.ribbon-select {
  height: 26px;
  padding: 0 6px;
  border-radius: 4px;
  border: 1px solid var(--border-strong);
  background: var(--paper);
  color: var(--text);
  font-family: var(--font-ui);
  font-size: 12px;
  max-width: 150px;
}

.ribbon-select-narrow { max-width: 46px; }

.ribbon-color {
  position: relative;
  display: flex;
  align-items: center;
  justify-content: center;
  width: 26px;
  height: 26px;
  border-radius: 4px;
  font-size: 12.5px;
  cursor: pointer;
}

.ribbon-color:hover { background: rgba(120,120,120,0.14); }

.ribbon-color input[type="color"] {
  position: absolute;
  inset: 0;
  opacity: 0;
  cursor: pointer;
}

.ribbon-styles { gap: 6px; align-items: stretch; }

.style-swatch {
  width: 64px;
  padding: 5px 4px 4px;
  border: 1px solid var(--border-strong);
  border-radius: 3px;
  background: var(--paper);
  color: var(--text);
  cursor: pointer;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 2px;
  overflow: hidden;
}
.style-swatch:hover { border-color: var(--purple-light); }
.style-swatch-preview {
  font-size: 15px;
  font-weight: 600;
  color: var(--purple-light);
  line-height: 1.1;
  white-space: nowrap;
}
.style-swatch-label {
  font-size: 9.5px;
  color: var(--text-muted);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  max-width: 100%;
}

.ribbon-placeholder {
  display: flex;
  align-items: center;
  padding: 0 6px;
  font-size: 12.5px;
  color: var(--text-muted);
}
.ribbon-placeholder-link {
  border: none;
  background: none;
  color: var(--purple-light);
  font-size: 12.5px;
  font-weight: 600;
  cursor: pointer;
  padding: 0 3px;
}
.ribbon-placeholder-link:hover { text-decoration: underline; }

.canvas {
  flex: 1;
  min-width: 0;
  display: flex;
  flex-direction: column;
  align-items: center;
  padding: 48px 40px;
  overflow-y: auto;
  background: var(--bg);
}

.canvas-stack {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 36px;
  width: 100%;
  transform-origin: top center;
  transition: transform 0.1s ease;
}

.canvas-page-wrap {
  width: 100%;
  max-width: 800px;
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.page-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 0 4px;
  font-family: var(--font-ui);
  font-size: 11px;
  color: var(--text-muted);
}

.page-remove-btn {
  border: none;
  border-radius: 10px;
  background: transparent;
  color: var(--text-muted);
  font-size: 11px;
  padding: 3px 9px;
  cursor: pointer;
  opacity: 0;
  transition: opacity 0.12s ease, color 0.12s ease, background 0.12s ease;
}
.canvas-page-wrap:hover .page-remove-btn,
.page-remove-btn:focus-visible { opacity: 1; }
.page-remove-btn:hover { color: #ef4444; background: rgba(239,68,68,0.12); }

.canvas-page {
  position: relative;
  width: 100%;
  max-width: 800px;
  background: var(--paper);
  color: var(--paper-text);
  border: 1px solid var(--border-strong);
  border-radius: 8px;
  padding: 56px 64px;
  box-shadow: 0 4px 24px rgba(0,0,0,0.08);
  transform-origin: top center;
  transition: transform 0.1s ease, box-shadow 0.15s ease, border-color 0.15s ease;
}

.canvas-page.is-current {
  border-color: var(--purple-light);
  box-shadow: 0 4px 24px rgba(0,0,0,0.08), 0 0 0 2px rgba(100,108,255,0.35);
}

.canvas-page-wrap.orientation-landscape,
.canvas-page-wrap.orientation-landscape .canvas-page { max-width: 1050px; }

.canvas-page.margins-narrow { padding: 32px 36px; }
.canvas-page.margins-wide { padding: 64px 120px; }

.canvas-page.page-border-solid { outline: 3px solid var(--purple-light); outline-offset: -14px; }
.canvas-page.page-border-double { outline: 6px double var(--purple-light); outline-offset: -16px; }

.page-watermark {
  position: absolute;
  top: 50%;
  left: 50%;
  transform: translate(-50%, -50%) rotate(-30deg);
  font-size: 60px;
  font-weight: 700;
  color: var(--text-muted);
  opacity: 0.16;
  pointer-events: none;
  white-space: nowrap;
  z-index: 0;
  user-select: none;
}

.doc-comment {
  background: rgba(255, 214, 92, 0.4);
  border-bottom: 2px dotted var(--purple-light);
  border-radius: 2px;
  padding: 0 1px;
  cursor: help;
}

.ribbon-swatches { gap: 6px; }
.color-swatch {
  width: 22px;
  height: 22px;
  flex-shrink: 0;
  border-radius: 50%;
  border: 2px solid var(--border-strong);
  cursor: pointer;
  padding: 0;
  transition: transform 0.1s ease;
}
.color-swatch:hover { transform: scale(1.12); }
.color-swatch.on { box-shadow: 0 0 0 2px var(--panel), 0 0 0 4px var(--purple-light); }

.ribbon-btn.active {
  background: rgba(100,108,255,0.2);
  border-color: var(--border-strong);
  color: var(--purple-light);
}

.symbol-btn {
  width: 26px;
  height: 26px;
  border: 1px solid var(--border-strong);
  border-radius: 4px;
  background: var(--paper);
  color: var(--text);
  font-size: 14px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
}
.symbol-btn:hover { border-color: var(--purple-light); background: rgba(100,108,255,0.1); }

.pen-swatch {
  width: 24px;
  height: 24px;
  border-radius: 6px;
  border: 2px solid var(--border-strong);
  cursor: pointer;
  padding: 0;
  transition: transform 0.1s ease;
}
.pen-swatch:hover { transform: scale(1.1); border-color: var(--purple-light); }

.canvas-rule {
  height: 2px;
  width: 48px;
  margin-bottom: 22px;
  border-radius: 2px;
  background: linear-gradient(90deg, var(--purple), var(--cyan));
}

.canvas-title {
  display: block;
  width: 100%;
  border: none;
  outline: none;
  background: transparent;
  color: var(--text);
  font-family: Georgia, serif;
  font-size: 32px;
  font-weight: 700;
  margin-bottom: 26px;
}

.canvas-title::placeholder { color: rgba(120,120,120,0.5); }

.canvas-input {
  min-height: 720px;
  outline: none;
  font-size: 19px;
  line-height: 1.8;
  color: var(--text);
}

.canvas-input h1 { font-size: 28px; margin: 0.6em 0 0.3em; }
.canvas-input h2 { font-size: 23px; margin: 0.6em 0 0.3em; }
.canvas-input h3 { font-size: 19px; margin: 0.6em 0 0.3em; }
.canvas-input p { margin: 0 0 0.8em; }
.canvas-input ul, .canvas-input ol { margin: 0 0 0.8em; padding-left: 1.4em; }

.canvas-input .doc-table {
  border-collapse: collapse;
  width: 100%;
  margin: 0 0 1em;
  font-size: 0.85em;
}
.canvas-input .doc-table td {
  border: 1px solid var(--border-strong);
  padding: 6px 10px;
  min-width: 40px;
}

.canvas-input .doc-toc {
  border: 1px solid var(--border-strong);
  border-radius: 8px;
  padding: 14px 18px;
  margin: 0 0 1em;
  background: rgba(120,120,120,0.06);
}
.canvas-input .doc-toc p { margin: 0.25em 0; }
.canvas-input .doc-toc a { color: var(--purple-light); text-decoration: none; }
.canvas-input .doc-toc a:hover { text-decoration: underline; }
.canvas-input .doc-toc .toc-h2 { padding-left: 1.2em; }
.canvas-input .doc-toc .toc-h3 { padding-left: 2.4em; font-size: 0.92em; }

.canvas-input .footnote-ref {
  color: var(--purple-light);
  cursor: default;
}
.canvas-input .footnote-text {
  font-size: 0.82em;
  color: var(--text-muted);
  border-top: 1px solid var(--border);
  padding-top: 6px;
  margin-top: 2em;
}

.canvas-status {
  width: 100%;
  max-width: 800px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  padding-top: 14px;
  margin-top: 8px;
  border-top: 1px solid var(--border);
  font-family: var(--font-ui);
  font-size: 11px;
  color: var(--text-muted);
}

.canvas-status-left {
  display: flex;
  align-items: center;
  gap: 12px;
  flex-wrap: wrap;
  min-width: 0;
}

.canvas-status-right {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-shrink: 0;
}

.canvas-status-sep {
  width: 1px;
  height: 12px;
  background: var(--border-strong);
  flex-shrink: 0;
}

.canvas-status-item { display: flex; align-items: center; gap: 5px; }
.canvas-status-icon { font-size: 11px; }

.canvas-status-btn {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 24px;
  height: 24px;
  border: none;
  border-radius: 5px;
  background: transparent;
  color: var(--text-muted);
  font-size: 13px;
  cursor: pointer;
}
.canvas-status-btn:hover { background: rgba(120,120,120,0.12); color: var(--text); }
.canvas-status-btn.active { background: rgba(100,108,255,0.16); color: var(--purple-light); }

.zoom-control {
  display: flex;
  align-items: center;
  gap: 6px;
}

.zoom-btn {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 20px;
  height: 20px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-muted);
  font-size: 13px;
  line-height: 1;
  cursor: pointer;
}
.zoom-btn:hover { background: rgba(120,120,120,0.12); color: var(--text); }

.zoom-slider {
  width: 80px;
  accent-color: var(--purple-light);
  cursor: pointer;
}

.zoom-label {
  width: 34px;
  flex-shrink: 0;
  color: var(--text-muted);
}

/* ============ MODERN UI LAYER ============
   Shared widget styling, driven entirely by the tokens defined per theme.
   Diary keeps its scrapbook overrides (they have higher specificity). */

.app {
  letter-spacing: -0.003em;
  line-height: 1.4;
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
}
.app button, .app select, .app input { font-family: inherit; }
.app button, .app select, .app .search-bar, .app .note-card-thumb, .app .rail-nav-item {
  transition: background-color 0.14s ease, border-color 0.14s ease, color 0.14s ease,
    box-shadow 0.18s ease, transform 0.18s ease, opacity 0.14s ease;
}

/* icons: lighter, consistent stroke */
.app svg[stroke-width="2"] { stroke-width: 1.75; }
.app svg { flex-shrink: 0; }

/* keyboard focus */
.app :is(button, select, [role="button"]):focus-visible,
.app .ribbon-color:focus-within,
.app .zoom-slider:focus-visible {
  outline: 2px solid var(--purple-light);
  outline-offset: 2px;
}

/* slim scrollbars */
.app * { scrollbar-width: thin; scrollbar-color: var(--border-strong) transparent; }
.app *::-webkit-scrollbar { width: 12px; height: 12px; }
.app *::-webkit-scrollbar-track { background: transparent; }
.app *::-webkit-scrollbar-thumb {
  background: var(--border-strong);
  border-radius: 999px;
  border: 3px solid transparent;
  background-clip: padding-box;
}
.app *::-webkit-scrollbar-thumb:hover { background: var(--text-muted); background-clip: padding-box; }

/* ---------- sidebar rail ---------- */
.rail { border-radius: 20px; padding: 16px 10px; box-shadow: var(--shadow-sm); }
.rail-profile { border-radius: 12px; }
.rail-profile:hover { background: var(--hover); border-color: transparent; }
.rail-avatar { box-shadow: 0 0 0 2px var(--panel), 0 0 0 3px var(--border-strong); }
.rail-profile-name { font-weight: 600; }
.rail-profile-caret { display: flex; color: var(--text-muted); }

.rail-nav-item {
  height: 36px;
  gap: 10px;
  border-radius: var(--r-md);
  font-weight: 500;
  color: var(--text);
}
.rail-nav-item:hover { background: var(--hover); }
.rail-nav-item.active { background: var(--accent-soft); color: var(--purple-light); font-weight: 600; }
.rail-nav-icon { width: 20px; font-size: 0; color: var(--text-muted); }
.rail-nav-item:hover .rail-nav-icon { color: var(--text); }
.rail-nav-item.active .rail-nav-icon { color: var(--purple-light); }
.rail-nav-icon svg { width: 17px; height: 17px; }
.rail-nav-count {
  font-family: var(--font-app);
  font-size: 12px;
  font-weight: 500;
  font-variant-numeric: tabular-nums;
}
.rail-nav-item.active .rail-nav-count { color: var(--purple-light); }
.rail-nav-caret { display: flex; align-items: center; justify-content: center; width: 16px; }
.rail-nav-divider { background: var(--border); margin: 8px 8px; }

.theme-toggle {
  background: var(--field);
  border: 1px solid var(--border);
  margin-bottom: 6px;
  height: 38px;
}
.theme-toggle:hover { background: var(--hover); }
.theme-toggle .rail-nav-icon { color: var(--purple-light); font-size: 0; }
.rail.collapsed .theme-toggle { border-color: transparent; }

.folder-item { padding-left: 12px; height: 32px; }
.folder-item .rail-nav-label { font-weight: 450; }
.folder-item.active .rail-nav-label { font-weight: 600; }
.folder-add-btn {
  width: 22px; height: 22px; border-radius: 7px; margin-right: 2px;
  background: var(--hover); color: var(--text-muted);
}
.folder-add-btn:hover { background: var(--accent-soft-strong); color: var(--purple-light); }
.folder-row-actions { gap: 1px; }
.folder-row-actions button { width: 24px; height: 24px; border-radius: 7px; font-size: 0; }
.folder-row-actions button:hover { background: var(--pressed); color: var(--text); }
.folder-row-actions button[aria-label="Delete folder"]:hover { background: var(--danger-soft); color: var(--danger); }
.folder-rename-input { border-radius: 8px; padding: 4px 8px; box-shadow: 0 0 0 3px var(--ring); }

.rail-edge-toggle {
  width: 24px; height: 24px; right: -12px;
  background: var(--panel); color: var(--text-muted);
  border: 1px solid var(--border-strong); box-shadow: var(--shadow-sm);
  font-size: 0;
}
.rail-edge-toggle:hover { color: var(--text); background: var(--panel); border-color: var(--text-muted); box-shadow: var(--shadow-md); }
.rail-edge-toggle.collapsed { right: -12px; }

/* ---------- home header & controls ---------- */
.home-title { font-size: 26px; font-weight: 700; letter-spacing: -0.025em; line-height: 1.2; margin: 0; }
.breadcrumb { font-size: 12.5px; gap: 6px; }
.breadcrumb-sep { display: flex; align-items: center; color: var(--text-muted); opacity: 0.7; }
.breadcrumb-current { font-weight: 500; }

.topbar-btn {
  height: 36px; padding: 0 14px; gap: 7px;
  border-radius: var(--r-md);
  border: 1px solid var(--border-strong);
  background: var(--panel);
  color: var(--text);
  font-size: 13px; font-weight: 500;
  box-shadow: var(--shadow-sm);
}
.topbar-btn:hover { background: var(--hover); }
.topbar-btn:active { transform: translateY(0.5px); }
.topbar-btn.active { background: var(--accent-soft); border-color: transparent; color: var(--purple-light); }
.topbar-btn.primary {
  background: var(--accent); border-color: transparent; color: #fff; font-weight: 600;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.2), inset 0 1px 0 rgba(255, 255, 255, 0.14);
}
.topbar-btn.primary:hover { background: var(--accent-hover); }
.topbar-icon { font-size: 0; opacity: 0.85; }

.search-bar {
  height: 36px; padding: 0 12px; min-width: 220px; gap: 8px;
  border-radius: var(--r-md);
  border: 1px solid var(--border-strong);
  background: var(--panel);
  box-shadow: var(--shadow-sm);
}
.search-bar:focus-within { border-color: var(--purple); box-shadow: 0 0 0 3px var(--ring); }
.search-bar input { font-size: 13px; min-width: 0; }
.search-bar input::placeholder { color: var(--text-muted); }
.search-icon { font-size: 0; }

.kebab-btn {
  width: 36px; height: 36px; border-radius: var(--r-md);
  border: 1px solid var(--border-strong); background: var(--panel);
  box-shadow: var(--shadow-sm); font-size: 0;
}
.kebab-btn:hover { background: var(--hover); }

.kebab-dropdown, .card-submenu {
  background: var(--menu-bg);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 5px;
  box-shadow: var(--shadow-lg);
  animation: menu-pop 0.14s ease-out;
  transform-origin: top right;
}
.card-submenu { transform-origin: top left; }
.kebab-dropdown { top: 44px; min-width: 200px; }
.kebab-dropdown button, .card-submenu button {
  display: flex; align-items: center; gap: 8px;
  padding: 8px 10px; border-radius: 8px;
  font-size: 13px; font-weight: 450; color: var(--text);
}
.kebab-dropdown button:hover, .card-submenu button:hover { background: var(--hover); }
.kebab-dropdown button.danger { color: var(--danger); }
.kebab-dropdown button.danger:hover { background: var(--danger-soft); }
.kebab-divider { margin: 5px 4px; }
.rail-profile-dropdown { top: 52px; }
.selection-move-menu { top: 38px; }
@keyframes menu-pop {
  from { opacity: 0; transform: translateY(-4px) scale(0.98); }
  to { opacity: 1; transform: none; }
}

.sort-header { font-size: 12px; gap: 4px; }
.sort-label { font-family: var(--font-app); font-size: 12px; font-weight: 500; }
.sort-divider { font-size: 0; width: 1px; height: 12px; background: var(--border-strong); margin: 0 4px; }
.sort-dir {
  display: flex; align-items: center; justify-content: center;
  width: 26px; height: 26px; border-radius: 7px; font-size: 0;
}
.sort-dir:hover { background: var(--hover); }
.empty-state { padding: 64px 0; text-align: center; font-size: 14px; color: var(--text-muted); }

/* ---------- note cards ---------- */
.card-grid { gap: 22px; }
.note-card-thumb {
  border-radius: 16px;
  border: 1px solid var(--border-strong);
  box-shadow: var(--shadow-sm);
}
.note-card-snippet { font-size: 12px; line-height: 1.5; }
.note-card:hover .note-card-thumb {
  border-color: var(--note-accent, var(--purple));
  box-shadow: var(--shadow-md);
}
.app:not(.diary) .note-card:hover .note-card-thumb { transform: translateY(-2px); }
.note-card.selected .note-card-thumb {
  border-color: var(--purple);
  box-shadow: 0 0 0 3px var(--ring);
}
.note-card-caption { font-size: 13px; font-weight: 550; letter-spacing: -0.005em; }
.note-card-date { font-family: var(--font-app); font-size: 11.5px; font-variant-numeric: tabular-nums; }
.caption-star { color: var(--warning); }
.caption-lock { color: var(--text-muted); }
.card-grid.list .note-card { border-radius: 12px; }

.note-card-star, .note-card-restore, .note-card-delete {
  width: 28px; height: 28px; border-radius: 9px;
  background: var(--glass); color: var(--glass-text);
  backdrop-filter: blur(8px); -webkit-backdrop-filter: blur(8px);
  box-shadow: var(--shadow-sm); font-size: 0;
  display: flex; align-items: center; justify-content: center;
}
.note-card-star:hover, .note-card-restore:hover { color: var(--purple-light); }
.note-card-star.on { color: var(--warning); }
.note-card-delete:hover { background: var(--danger); color: #fff; }
.note-card-select {
  width: 26px; height: 26px; border-radius: 50%;
  border: 1.5px solid var(--border-strong);
  background: var(--glass); box-shadow: var(--shadow-sm);
}
.note-card-select:hover { border-color: var(--purple); background: var(--accent-soft-strong); }
.note-card-select-dot { width: 0; height: 0; }

.select-check {
  width: 24px; height: 24px; border-radius: 50%;
  border: 1.5px solid var(--border-strong);
  background: var(--glass); box-shadow: var(--shadow-sm);
  justify-content: center; font-size: 0;
}
.select-check.on { background: var(--accent); border-color: var(--accent); color: #fff; }

/* ---------- selection bar ---------- */
.selection-topbar {
  gap: 8px; padding: 8px 10px 8px 12px;
  border-radius: 14px; box-shadow: var(--shadow-md);
}
.app.dark .selection-topbar, .app.plaid .selection-topbar { background: var(--bar-bg); }
.selection-cancel { height: 32px; padding: 0 12px 0 8px; border-radius: 8px; gap: 8px; }
.selection-cancel:hover { opacity: 1; background: rgba(255, 255, 255, 0.1); }
.selection-topbar-actions { gap: 2px; }
.selection-action {
  height: 32px; padding: 0 11px; gap: 7px;
  border-radius: 8px; font-size: 13px; font-weight: 500;
}
.selection-action:hover { background: rgba(255, 255, 255, 0.1); color: #fff; }
.selection-action:disabled:hover { background: transparent; color: #f4f4f6; }
.selection-action.danger:hover { background: rgba(255, 90, 95, 0.2); color: #ff9094; }
.selection-action-icon { font-size: 0; opacity: 0.9; }
.selection-action.select-all.on { color: #b4bfff; }
.selection-action.select-all.on:hover { color: #fff; }

/* ---------- floating action button & toast ---------- */
.fab-new-note {
  height: 44px; padding: 0 20px 0 16px; gap: 8px;
  border-radius: 14px; border: none;
  background: var(--accent); color: #fff;
  backdrop-filter: none; -webkit-backdrop-filter: none;
  box-shadow: 0 10px 24px -6px rgba(79, 70, 229, 0.55), 0 2px 4px rgba(15, 23, 42, 0.14), inset 0 1px 0 rgba(255, 255, 255, 0.16);
}
.app.dark .fab-new-note, .app.plaid .fab-new-note {
  box-shadow: 0 12px 28px -6px rgba(91, 108, 242, 0.55), 0 2px 4px rgba(0, 0, 0, 0.35), inset 0 1px 0 rgba(255, 255, 255, 0.16);
}
.fab-new-note:hover { background: var(--accent-hover); transform: translateY(-1px); }
.fab-new-note:active { transform: translateY(0); }
.fab-icon { font-size: 0; }
.fab-label { font-size: 14px; font-weight: 600; letter-spacing: -0.005em; }

.toast {
  bottom: 28px; left: 50%; right: auto;
  max-width: min(90vw, 440px);
  padding: 10px 16px; border-radius: 12px;
  font-size: 13px; font-weight: 500; line-height: 1.4;
  box-shadow: var(--shadow-lg);
  z-index: 30;
  transform: translateX(-50%);
  animation: toast-pop 0.18s ease-out;
}
@keyframes toast-pop {
  from { opacity: 0; transform: translateX(-50%) translateY(8px); }
  to { opacity: 1; transform: translateX(-50%); }
}

/* theme-specific touch-ups */
.app.diary .fab-new-note {
  background: var(--accent); border-color: transparent; color: #fff;
  box-shadow: var(--shadow-md);
}
.app.diary .fab-new-note:hover { background: var(--accent-hover); }
.app.plaid .rail-edge-toggle { background: #161d36; }
.app.diary .topbar-btn { color: #5a3d36; }
.app.diary .note-card-date { color: rgba(253, 243, 236, 0.88); }
.sort-label { color: var(--text); }
.app.diary .zoom-slider { background: rgba(253, 243, 236, 0.35); }
.app.diary .zoom-slider::-moz-range-track { background: rgba(253, 243, 236, 0.35); }
.app.diary .canvas-status-icon.saved { color: #b7e0ae; }
.app.diary .canvas-status-icon.unsaved { color: #f5d58f; }

/* ---------- editor top bar ---------- */
.word-topbar { padding: 8px 14px; gap: 12px; }
.word-return-btn { height: 32px; padding: 0 12px 0 9px; border-radius: 8px; font-weight: 500; }
.word-return-btn:hover, .word-icon-btn:hover { background: var(--hover); }
.word-icon-btn { width: 32px; height: 32px; border-radius: 8px; font-size: 0; color: var(--text); }
.word-topbar-divider { height: 16px; margin: 0 6px; }
.word-topbar-title { font-weight: 600; letter-spacing: -0.01em; }
.word-topbar-app { font-weight: 450; }
.word-topbar-user { font-weight: 500; }
.word-share-btn {
  height: 32px; padding: 0 14px; gap: 7px;
  border-radius: var(--r-md);
  background: var(--accent);
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.2), inset 0 1px 0 rgba(255, 255, 255, 0.14);
}
.word-share-btn:hover { background: var(--accent-hover); filter: none; }
.menubar-lock-badge { border-radius: 999px; padding: 3px 10px; background: var(--danger-soft); color: var(--danger); }

/* ---------- ribbon ---------- */
.word-ribbon-tabs { gap: 2px; padding: 6px 12px 0; }
.word-ribbon-tab {
  height: 28px; padding: 0 12px; margin-bottom: 6px;
  border: none; border-radius: 8px;
  font-size: 12.5px; font-weight: 500; color: var(--text-muted);
}
.word-ribbon-tab:hover { background: var(--hover); color: var(--text); }
.word-ribbon-tab.active { background: var(--accent-soft); color: var(--purple-light); font-weight: 600; }
.word-ribbon-tab-file { margin-right: 6px; background: var(--accent); color: #fff; font-weight: 600; }
.word-ribbon-tab-file:hover { background: var(--accent-hover); color: #fff; }
.word-ribbon-tab-file.active { background: var(--accent); color: #fff; }
.ribbon-collapse-toggle { width: 28px; height: 28px; margin-bottom: 6px; border-radius: 8px; font-size: 0; }

.word-ribbon-body { padding: 8px 12px 10px; min-height: 86px; }
.ribbon-group { padding: 0 12px; gap: 6px; }
.ribbon-group-content { gap: 4px; }
.ribbon-group-wide .ribbon-group-content-flow { max-width: 780px; }
.ribbon-row { gap: 4px; }
.ribbon-group-label { font-size: 11px; font-weight: 500; letter-spacing: 0.01em; color: var(--text-muted); gap: 3px; }
.ribbon-launcher { width: 16px; height: 16px; border-radius: 5px; font-size: 0; }
.ribbon-launcher:hover { background: var(--hover); color: var(--purple-light); }
.ribbon-launcher-tall { width: 20px; height: 100%; }

.ribbon-btn {
  min-width: 28px; height: 28px; padding: 0 7px; gap: 6px;
  border-radius: 7px; border: 1px solid transparent;
  font-size: 12.5px; font-weight: 500;
}
.ribbon-btn svg { width: 16px; height: 16px; }
.ribbon-btn:hover { background: var(--hover); border-color: transparent; }
.ribbon-btn:active { background: var(--pressed); }
.ribbon-btn.active { background: var(--accent-soft-strong); border-color: transparent; color: var(--purple-light); }
.ribbon-btn-labeled { height: 32px; padding: 0 12px; font-size: 12.5px; background: var(--field); border-color: var(--border); }
.ribbon-btn-labeled:hover { background: var(--hover); border-color: var(--border-strong); }
.ribbon-btn-row { height: 26px; font-size: 12.5px; }
.ribbon-btn-row svg { width: 14px; height: 14px; }
.ribbon-btn-big { width: 54px; height: 100%; gap: 4px; border-radius: 10px; font-size: 11.5px; }
.ribbon-btn-big svg { width: 22px; height: 22px; color: var(--purple-light); }
.font-step { display: inline-flex; align-items: flex-start; gap: 1px; font-size: 13.5px; font-weight: 600; line-height: 1; }
.font-step svg { width: 9px; height: 9px; margin-top: -1px; color: var(--text-muted); }

.ribbon-select {
  -webkit-appearance: none; appearance: none;
  height: 28px; padding: 0 26px 0 10px;
  border-radius: 8px; border: 1px solid var(--border-strong);
  background-color: var(--panel);
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%238b90a3' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='m6 9 6 6 6-6'/%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 8px center;
  background-size: 12px;
  color: var(--text);
  font-family: var(--font-app); font-size: 12.5px; font-weight: 500;
  max-width: 150px; cursor: pointer;
  box-shadow: var(--shadow-sm);
}
.ribbon-select:hover { border-color: var(--text-muted); }
.ribbon-select:focus { outline: none; border-color: var(--purple); box-shadow: 0 0 0 3px var(--ring); }
.ribbon-select-narrow { min-width: 64px; max-width: 120px; padding-right: 24px; }

.ribbon-color { width: 28px; height: 28px; border-radius: 7px; color: var(--text); }
.ribbon-color:hover { background: var(--hover); }
.ribbon-swatches { gap: 7px; }
.color-swatch {
  width: 22px; height: 22px; border: 2px solid var(--panel);
  box-shadow: 0 0 0 1px var(--border-strong);
}
.color-swatch:hover { transform: scale(1.1); }
.color-swatch.on { box-shadow: 0 0 0 1px var(--panel), 0 0 0 3px var(--purple); }
.pen-swatch { width: 22px; height: 22px; border-radius: 50%; border: 2px solid var(--panel); box-shadow: 0 0 0 1px var(--border-strong); }
.pen-swatch:hover { transform: scale(1.1); border-color: var(--panel); box-shadow: 0 0 0 1px var(--border-strong), 0 0 0 3px var(--ring); }
.symbol-btn { width: 28px; height: 28px; border-radius: 7px; border-color: var(--border); background: var(--field); }
.symbol-btn:hover { border-color: transparent; background: var(--accent-soft-strong); color: var(--purple-light); }

.ribbon-styles { gap: 6px; }
.style-swatch {
  width: 70px; padding: 9px 3px 7px; gap: 5px;
  border-radius: 10px; border: 1px solid var(--border);
  background: var(--panel); overflow: hidden;
}
.style-swatch:hover { border-color: var(--purple); background: var(--accent-soft); }
.style-swatch-preview { max-width: 100%; font-size: 12.5px; letter-spacing: -0.02em; overflow: hidden; }
.style-swatch-label { font-size: 10.5px; }
.ribbon-placeholder-link { border-radius: 6px; }

/* ---------- page canvas & status bar ---------- */
.canvas { padding: 40px; }
.canvas-page {
  border-radius: 10px;
  border: 1px solid var(--border);
  box-shadow: var(--shadow-md);
}
.canvas-page.is-current { border-color: var(--border-strong); box-shadow: var(--shadow-md), 0 0 0 2px var(--ring); }
.canvas-input h1, .canvas-input h2, .canvas-input h3 { letter-spacing: -0.02em; line-height: 1.25; font-weight: 700; }
.page-meta { font-family: var(--font-app); font-size: 12px; font-weight: 500; font-variant-numeric: tabular-nums; }
.page-remove-btn { border-radius: 8px; padding: 4px 10px; font-size: 12px; }
.page-remove-btn:hover { color: var(--danger); background: var(--danger-soft); }
.new-page-btn { height: 38px; padding: 0 18px; border-radius: var(--r-md); font-weight: 500; }
.new-page-btn:hover { border-color: var(--purple); background: var(--accent-soft); color: var(--purple-light); }

.canvas-status { font-family: var(--font-app); font-size: 12px; font-weight: 450; gap: 16px; }
.canvas-status-left { gap: 10px; }
.canvas-status-right { gap: 6px; }
.canvas-status-sep { height: 14px; background: var(--border); }
.canvas-status-item { gap: 6px; }
.canvas-status-icon { display: flex; font-size: 0; color: var(--text-muted); }
.canvas-status-icon.saved { color: var(--success); }
.canvas-status-icon.unsaved { color: var(--warning); }
.canvas-status-btn { width: 28px; height: 28px; border-radius: 7px; font-size: 0; }
.canvas-status-btn:hover { background: var(--hover); }
.canvas-status-btn.active { background: var(--accent-soft-strong); color: var(--purple-light); }
.zoom-control { gap: 8px; }
.zoom-btn { width: 24px; height: 24px; border-radius: 7px; font-size: 0; }
.zoom-btn:hover { background: var(--hover); }
.zoom-label { width: 40px; font-variant-numeric: tabular-nums; text-align: right; font-weight: 500; }
.zoom-slider {
  -webkit-appearance: none; appearance: none;
  width: 96px; height: 4px; border-radius: 999px;
  background: var(--border-strong); accent-color: var(--purple);
}
.zoom-slider::-webkit-slider-runnable-track { height: 4px; border-radius: 999px; background: transparent; }
.zoom-slider::-webkit-slider-thumb {
  -webkit-appearance: none; appearance: none;
  width: 14px; height: 14px; margin-top: -5px; border-radius: 50%;
  background: var(--panel); border: 2px solid var(--purple);
  box-shadow: var(--shadow-sm); cursor: pointer; transition: transform 0.12s ease;
}
.zoom-slider::-webkit-slider-thumb:hover { transform: scale(1.18); }
.zoom-slider::-moz-range-track { height: 4px; border-radius: 999px; background: var(--border-strong); }
.zoom-slider::-moz-range-thumb {
  width: 10px; height: 10px; border-radius: 50%;
  background: var(--panel); border: 2px solid var(--purple); cursor: pointer;
}

@media (prefers-reduced-motion: reduce) {
  .app *, .app *::before, .app *::after { transition: none !important; animation: none !important; }
}

@media print {
  .rail, .word-topbar, .word-ribbon, .canvas-status, .new-page-row, .home-header, .breadcrumb, .sort-header, .page-meta { display: none; }
  .canvas { padding: 0; overflow: visible; }
  .canvas-stack { transform: none !important; zoom: 1 !important; gap: 0; }
  .canvas-page { box-shadow: none; max-width: 100%; page-break-after: always; border: none; }
}

/* phone layout, scoped to .device.is-mobile (auto below 720px, or forced by the switcher) */
:where(.device.is-mobile) .home-layout { flex-direction: column; padding: 12px; gap: 12px; }
:where(.device.is-mobile) .rail { width: 100% !important; flex-direction: row; flex-wrap: wrap; border-radius: 18px; padding: 10px 14px; }
:where(.device.is-mobile) .rail-nav { flex-direction: row; flex-wrap: wrap; }
:where(.device.is-mobile) .rail-nav .rail-nav-item { width: auto; }
:where(.device.is-mobile) .rail-nav-divider,
:where(.device.is-mobile) .folder-item,
:where(.device.is-mobile) .rail-edge-toggle { display: none; }
:where(.device.is-mobile) .home-header { align-items: flex-start; }
:where(.device.is-mobile) .home-header-actions { width: 100%; }
:where(.device.is-mobile) .search-bar { width: 100%; }
:where(.device.is-mobile) .card-grid { grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); gap: 14px; }
:where(.device.is-mobile) .word-topbar-app,
:where(.device.is-mobile) .word-topbar-user span:last-child { display: none; }
:where(.device.is-mobile) .word-ribbon-tabs { flex-wrap: nowrap; }
:where(.device.is-mobile) .word-ribbon-body { overflow-x: auto; flex-wrap: nowrap; }
:where(.device.is-mobile) .canvas { padding: 28px 20px; }
:where(.device.is-mobile) .canvas-page { padding: 32px 24px; }
:where(.device.is-mobile) .canvas-title { font-size: 26px; }
:where(.device.is-mobile) .canvas-status { flex-direction: column; align-items: flex-start; gap: 10px; }
:where(.device.is-mobile) .canvas-status-left { gap: 8px; }
:where(.device.is-mobile) .canvas-status-right { width: 100%; justify-content: space-between; }

/* ============ ACCESSIBILITY & SHARED HELPERS ============ */
.m-top, .m-search-row, .m-chips, .m-folders, .m-card-lead, .m-card-sub, .m-back, .m-format, .m-word-bar { display: none; }
.m-rd-head, .m-restore-label { display: none; }
.sr-only { position: absolute; width: 1px; height: 1px; margin: -1px; padding: 0; overflow: hidden; clip: rect(0 0 0 0); white-space: nowrap; border: 0; }
.m-folder-row .m-card-lead { display: flex; }

.skip-link {
  position: absolute; left: 12px; top: -64px; z-index: 100;
  display: flex; align-items: center; min-height: 44px; padding: 0 16px; border-radius: 10px;
  background: var(--accent); color: #fff; font-size: 14px; font-weight: 600; text-decoration: none;
}
.skip-link:focus { top: 12px; outline: 2px solid #fff; outline-offset: 2px; }
.home-main:focus { outline: none; }

/* entry cards: the title is the real button, stretched over the whole card */
button.note-card-open {
  background: none; border: none; padding: 0; margin: 0;
  font-family: inherit; line-height: inherit; letter-spacing: inherit;
  text-align: left; cursor: pointer;
}
.note-card-open::after { content: ""; position: absolute; inset: 0; border-radius: 16px; }
.note-card-open:focus-visible { outline: none; }
.note-card-open:focus-visible::after { outline: 2px solid var(--purple-light); outline-offset: 3px; }
.note-card-star, .note-card-restore, .note-card-delete, .note-card-select { z-index: 2; }
.select-check { pointer-events: none; }
.canvas-title::placeholder { color: var(--text-muted); opacity: 0.8; }

/* empty state */
.empty-state { display: flex; flex-direction: column; align-items: center; gap: 6px; }
.empty-state-icon {
  display: flex; align-items: center; justify-content: center;
  width: 56px; height: 56px; margin-bottom: 8px; border-radius: 50%;
  background: var(--field); color: var(--text-muted);
}
.empty-state-title { margin: 0; font-size: 16px; font-weight: 600; color: var(--text); }
.empty-state-hint { margin: 0; max-width: 280px; font-size: 14px; line-height: 1.5; color: var(--text-muted); }
.empty-cta {
  display: inline-flex; align-items: center; gap: 8px; height: 44px; margin-top: 14px; padding: 0 20px;
  border: none; border-radius: 12px; background: var(--accent); color: #fff;
  font-size: 14px; font-weight: 600; cursor: pointer;
}
.empty-cta:hover { background: var(--accent-hover); }
.app.diary .empty-state-title, .app.diary .empty-state-hint { color: #fdf3ec; }
.app.diary .empty-state-icon { background: rgba(0, 0, 0, 0.25); color: #fdf3ec; }
.kebab-dropdown button svg { color: var(--text-muted); }

/* larger targets on touch devices */
@media (pointer: coarse) and (max-width: 1024px) {
  .ribbon-btn { min-width: 40px; height: 40px; }
  .ribbon-btn-labeled, .ribbon-btn-row { height: 40px; }
  .ribbon-select, .word-ribbon-tab, .ribbon-collapse-toggle { height: 40px; }
  .word-icon-btn, .word-return-btn, .word-share-btn { min-height: 40px; min-width: 40px; }
  .canvas-status-btn, .zoom-btn { width: 40px; height: 40px; }
  .kebab-dropdown button, .card-submenu button { min-height: 44px; }
  .rail-nav-item { height: 44px; }
}

@media (forced-colors: active) {
  .note-card.selected, .m-nav-btn.active, .rail-nav-item.active { outline: 2px solid Highlight; }
}

/* ============ PHONE LAYOUT ============
   Under 720px the dashboard follows a compact "browse" pattern: top tabs with
   a settings menu, a search field with a Favorites switch, folder chips, and
   simple list rows with one circular action on the right. */
/* ============ IN-APP DIALOG ============ */
.dlg-backdrop {
  position: fixed; inset: 0; z-index: 1000; display: flex; align-items: center; justify-content: center;
  padding: max(16px, var(--safe-top, env(safe-area-inset-top))) 16px max(16px, env(safe-area-inset-bottom));
  background: rgba(10, 14, 28, 0.5); backdrop-filter: blur(2px);
}
.dlg {
  width: min(420px, 100%); max-height: 100%; overflow: auto; display: flex; flex-direction: column; gap: 12px;
  padding: 20px; border-radius: 16px; background: var(--menu-bg); color: var(--text);
  border: 1px solid var(--border-strong); box-shadow: var(--shadow-lg);
}
.dlg-title { margin: 0; font-size: 18px; font-weight: 650; letter-spacing: -0.01em; }
.dlg-message { margin: 0; font-size: 14.5px; line-height: 1.45; color: var(--text-muted); }
.dlg-field { display: flex; flex-direction: column; gap: 6px; }
.dlg-label { font-size: 13px; font-weight: 600; color: var(--text-muted); }
.dlg-input {
  width: 100%; box-sizing: border-box; padding: 11px 12px; border-radius: 10px; font: inherit; font-size: 16px;
  background: var(--field); color: var(--text); border: 1px solid var(--border-strong); outline: none; resize: vertical;
}
.dlg-input:focus { border-color: var(--purple); box-shadow: 0 0 0 3px var(--ring); }
.dlg-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 4px; }
.dlg-btn {
  min-height: 42px; padding: 0 18px; border-radius: 10px; font: inherit; font-size: 14.5px; font-weight: 600; cursor: pointer;
  background: transparent; color: var(--text); border: 1px solid var(--border-strong);
}
.dlg-btn:hover { background: var(--hover); }
.dlg-btn-primary { background: var(--accent); border-color: var(--accent); color: #fff; }
.dlg-btn-primary:hover { background: var(--accent-hover); }
.dlg-btn-danger { background: var(--danger); border-color: var(--danger); color: #fff; }
.dlg-btn-danger:hover { background: var(--danger); filter: brightness(0.92); }

/* phone layout, scoped to .device.is-mobile (auto below 720px, or forced by the switcher) */
:where(.device.is-mobile) .rail,
:where(.device.is-mobile) .breadcrumb,
:where(.device.is-mobile) .home-header,
:where(.device.is-mobile) .sort-header { display: none; }
:where(.device.is-mobile) .home-layout { padding: 0; gap: 0; }
:where(.device.is-mobile) .home-main,
:where(.device.is-mobile) .app.diary .home-main {
    display: flex; flex-direction: column;
    padding: max(8px, var(--safe-top, env(safe-area-inset-top))) 16px calc(100px + env(safe-area-inset-bottom));
    border: none; border-radius: 0;
  }
:where(.device.is-mobile) .home-main .toast { bottom: calc(88px + env(safe-area-inset-bottom)); }
/* tabs + settings */
:where(.device.is-mobile) .m-top { display: flex; align-items: center; gap: 12px; order: 1; flex: none; margin-bottom: 14px; }
:where(.device.is-mobile) .m-tabs { display: flex; flex: 1; border-bottom: 1px solid var(--border-strong); }
:where(.device.is-mobile) .m-tab {
    flex: 1; height: 48px; margin-bottom: -1px; padding: 0; background: transparent;
    border: none; border-bottom: 2px solid transparent;
    color: var(--text-muted); font-size: 16px; font-weight: 600; cursor: pointer;
  }
:where(.device.is-mobile) .m-tab.on { color: var(--text); border-bottom-color: var(--text); }
:where(.device.is-mobile) .m-icon-btn {
    display: flex; align-items: center; justify-content: center; flex: none;
    width: 44px; height: 44px; border-radius: 50%;
    border: 1px solid var(--border-strong); background: var(--panel); color: var(--text); cursor: pointer;
  }
:where(.device.is-mobile) .m-gear-wrap { position: relative; flex: none; }
:where(.device.is-mobile) .m-gear-menu { top: 52px; right: 0; min-width: 244px; }
:where(.device.is-mobile) .m-gear-menu button { min-height: 44px; }
:where(.device.is-mobile) .m-menu-check { margin-left: auto; color: var(--purple-light); }
:where(.device.is-mobile) .selecting .m-top { display: none; }
/* search + favorites switch */
:where(.device.is-mobile) .m-search-row { display: flex; align-items: center; gap: 12px; order: 2; flex: none; margin-bottom: 12px; }
:where(.device.is-mobile) .m-search { flex: 1; min-width: 0; width: auto; height: 44px; border-radius: 12px; background: var(--field); border: 1px solid var(--border); box-shadow: none; }
:where(.device.is-mobile) .m-search input { font-size: 16px; }
:where(.device.is-mobile) .m-switch {
    display: inline-flex; align-items: center; gap: 8px; flex: none; min-height: 44px; padding: 0;
    background: transparent; border: none; color: var(--text); cursor: pointer;
  }
:where(.device.is-mobile) .m-switch-label { font-size: 13px; font-weight: 600; }
:where(.device.is-mobile) .m-switch-track {
    position: relative; width: 40px; height: 24px; border-radius: 999px;
    background: var(--border-strong); transition: background-color 0.15s ease;
  }
:where(.device.is-mobile) .m-switch-thumb {
    position: absolute; top: 3px; left: 3px; width: 18px; height: 18px; border-radius: 50%;
    background: #fff; box-shadow: 0 1px 3px rgba(0, 0, 0, 0.3); transition: transform 0.15s ease;
  }
:where(.device.is-mobile) .m-switch.on .m-switch-track { background: var(--accent); }
:where(.device.is-mobile) .m-switch.on .m-switch-thumb { transform: translateX(16px); }
/* folder pills */
:where(.device.is-mobile) .m-chips {
    display: flex; flex: 0 0 auto; align-items: center; min-height: 52px; gap: 8px; order: 3; margin: 0 -16px 10px; padding: 6px 16px;
    overflow-x: auto; overflow-y: hidden; scrollbar-width: none; scroll-snap-type: x proximity; scroll-padding: 0 16px;
    -webkit-mask-image: linear-gradient(90deg, transparent 0, #000 12px, #000 calc(100% - 28px), transparent 100%);
    mask-image: linear-gradient(90deg, transparent 0, #000 12px, #000 calc(100% - 28px), transparent 100%);
  }
:where(.device.is-mobile) .m-chips::-webkit-scrollbar { display: none; }
:where(.device.is-mobile) .m-chip {
    display: inline-flex; align-items: center; gap: 8px; flex: none; height: 38px; padding: 0 15px;
    border: 1px solid var(--border-strong); border-radius: 999px; background: var(--panel); color: var(--text);
    font-size: 14px; font-weight: 600; letter-spacing: -0.005em; white-space: nowrap; cursor: pointer; scroll-snap-align: start;
    -webkit-tap-highlight-color: transparent;
    transition: background-color 0.15s ease, color 0.15s ease, border-color 0.15s ease, box-shadow 0.15s ease, transform 0.1s ease;
  }
:where(.device.is-mobile) .m-chip:active { transform: scale(0.96); }
:where(.device.is-mobile) .m-chip:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
:where(.device.is-mobile) .m-chip.on {
    background: var(--accent); border-color: var(--accent); color: #fff; font-weight: 700;
    box-shadow: 0 6px 14px -6px var(--accent);
  }
:where(.device.is-mobile) .m-chip-count {
    display: inline-flex; align-items: center; justify-content: center; min-width: 20px; height: 20px; padding: 0 6px;
    border-radius: 999px; background: var(--accent-soft-strong); color: var(--accent);
    font-size: 11.5px; font-weight: 700; line-height: 1; font-variant-numeric: tabular-nums;
  }
:where(.device.is-mobile) .m-chip.on .m-chip-count { background: rgba(255, 255, 255, 0.26); color: #fff; }
:where(.device.is-mobile) .m-chip-add {
    gap: 5px; padding: 0 14px 0 11px; background: transparent; border-style: dashed; border-color: var(--border-strong); color: var(--text-muted); font-weight: 600;
  }
:where(.device.is-mobile) .m-chip-add:active { background: var(--hover); }
/* neutral folder icon on the Manage folders list (replaces the coloured dot) */
/* folder icon takes the folder's pill colour, nudged toward the text colour so it stays readable on light themes */
.mf-icon { display: flex; flex: none; color: color-mix(in srgb, var(--chip, var(--text-muted)) 72%, var(--text)); }
:where(.device.is-mobile) .selection-topbar { order: 1; margin-bottom: 12px; }
:where(.device.is-mobile) .selection-topbar-actions { flex-wrap: wrap; overflow: visible; margin-left: 0; width: 100%; gap: 2px; }
:where(.device.is-mobile) .selection-action,
:where(.device.is-mobile) .selection-cancel { min-height: 44px; }
/* list rows */
:where(.device.is-mobile) .card-grid,
:where(.device.is-mobile) .card-grid.list { order: 4; display: flex; flex-direction: column; gap: 10px; }
:where(.device.is-mobile) .empty-state { order: 4; padding: 40px 16px; }
:where(.device.is-mobile) .note-card,
:where(.device.is-mobile) .card-grid.list .note-card {
    position: relative; display: grid; grid-template-columns: minmax(0, 1fr) auto auto;
    column-gap: 12px; row-gap: 2px; align-items: center; min-height: 72px; padding: 14px 16px;
    background: var(--panel); border: 1px solid var(--border); border-radius: 16px;
    transform: none !important;
  }
:where(.device.is-mobile) .note-card.selected { border-color: var(--purple); box-shadow: 0 0 0 3px var(--ring); }
:where(.device.is-mobile) .note-card-thumb,
:where(.device.is-mobile) .note-card-date,
:where(.device.is-mobile) .card-grid.list .note-card-date,
:where(.device.is-mobile) .app.diary .note-card-date { display: none; }
:where(.device.is-mobile) .note-card-caption,
:where(.device.is-mobile) .app.diary .note-card-caption {
    grid-column: 1; grid-row: 1; align-self: end; min-width: 0;
    font-size: 16px; font-weight: 600; color: var(--text);
  }
:where(.device.is-mobile) .note-card-open::after { border-radius: 16px; }
:where(.device.is-mobile) .m-card-sub {
    display: block; grid-column: 1; grid-row: 2; align-self: start; min-width: 0;
    font-size: 13.5px; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  }
:where(.device.is-mobile) .note-card-star,
:where(.device.is-mobile) .note-card-restore,
:where(.device.is-mobile) .note-card-delete,
:where(.device.is-mobile) .select-check {
    position: relative; opacity: 1; grid-column: 2; grid-row: 1 / span 2;
    width: 40px; height: 40px; margin: 0 -4px 0 0; border-radius: 50%;
    background: transparent; border: 1.5px solid var(--border-strong); box-shadow: none;
    backdrop-filter: none; -webkit-backdrop-filter: none; color: var(--text-muted);
  }
:where(.device.is-mobile) .note-card-star svg,
:where(.device.is-mobile) .note-card-restore svg,
:where(.device.is-mobile) .note-card-delete svg { width: 18px; height: 18px; }
:where(.device.is-mobile) .note-card-delete { grid-column: 3; }
:where(.device.is-mobile) .note-card-star.on { background: var(--accent-soft); border-color: transparent; color: var(--warning); }
:where(.device.is-mobile) .select-check { width: 28px; height: 28px; margin: 0; }
:where(.device.is-mobile) .select-check.on { background: var(--accent); border-color: var(--accent); color: #fff; }
:where(.device.is-mobile) .note-card-select { display: none; }
/* new entry button */
:where(.device.is-mobile) .fab-new-note {
    display: flex; position: fixed; z-index: 25; right: 16px;
    bottom: calc(16px + env(safe-area-inset-bottom)); height: 52px; padding: 0 20px 0 16px; border-radius: 16px;
  }
:where(.device.is-mobile) .seg-folders .fab-new-note { display: none; }
/* folders screen (Manage folders) */
:where(.device.is-mobile) .seg-folders .card-grid,
:where(.device.is-mobile) .seg-folders .empty-state,
:where(.device.is-mobile) .seg-folders .m-search-row,
:where(.device.is-mobile) .seg-folders .m-chips,
:where(.device.is-mobile) .seg-folders .selection-topbar,
:where(.device.is-mobile) .seg-folders .fab-new-note { display: none; }
:where(.device.is-mobile) .seg-folders .m-folders { display: flex; flex-direction: column; gap: 10px; order: 1; }
:where(.device.is-mobile) .m-back {
    display: inline-flex; align-items: center; align-self: flex-start; gap: 4px;
    min-height: 44px; margin: 0 0 0 -8px; padding: 0 12px 0 6px; border: none; border-radius: 12px;
    background: transparent; color: var(--purple-light); font-size: 15px; font-weight: 600; cursor: pointer;
  }
:where(.device.is-mobile) .m-folders-head { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-bottom: 6px; }
:where(.device.is-mobile) .m-folders-title { margin: 0; font-size: 28px; font-weight: 700; letter-spacing: -0.03em; line-height: 1.15; color: var(--text); }
:where(.device.is-mobile) .m-pill-btn {
    display: inline-flex; align-items: center; gap: 6px; height: 44px; padding: 0 16px;
    border: 1px solid var(--border-strong); border-radius: 12px; background: var(--panel);
    color: var(--text); font-size: 14px; font-weight: 600; cursor: pointer;
  }
:where(.device.is-mobile) .m-folder-group { display: flex; flex-direction: column; gap: 8px; }
:where(.device.is-mobile) .m-section-label { margin: 14px 4px 2px; font-size: 12.5px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; color: var(--text-muted); }
:where(.device.is-mobile) .m-folder-item { display: flex; align-items: stretch; background: var(--panel); border: 1px solid var(--border); border-radius: 16px; }
:where(.device.is-mobile) .m-folder-row {
    display: flex; align-items: center; gap: 12px; flex: 1; min-width: 0; min-height: 68px; width: 100%; padding: 12px 8px 12px 14px;
    background: var(--panel); border: 1px solid var(--border); border-radius: 16px; color: inherit; font: inherit; text-align: left; cursor: pointer;
  }
:where(.device.is-mobile) .m-folder-item .m-folder-row { background: transparent; border: none; }
:where(.device.is-mobile) .m-folder-row:active { background: var(--pressed); }
:where(.device.is-mobile) .m-folder-actions { display: flex; align-items: center; flex: none; padding-right: 4px; }
:where(.device.is-mobile) .m-card-lead {
    display: flex; flex: none; width: 44px; height: 44px; border-radius: 50%;
    align-items: center; justify-content: center; background: var(--field); color: var(--text-muted);
  }
:where(.device.is-mobile) .m-folder-text { display: flex; flex-direction: column; flex: 1; min-width: 0; gap: 2px; }
:where(.device.is-mobile) .m-folder-name { font-size: 16px; font-weight: 600; color: var(--text); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
:where(.device.is-mobile) .m-folder-count { font-size: 13.5px; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
:where(.device.is-mobile) .m-folder-chevron { margin-right: 8px; color: var(--text-muted); flex: none; }
:where(.device.is-mobile) .m-mini-btn {
    width: 44px; height: 44px; flex: none; border: none; border-radius: 50%;
    background: transparent; color: var(--text-muted); display: flex; align-items: center; justify-content: center; cursor: pointer;
  }
:where(.device.is-mobile) .m-mini-btn:active { background: var(--pressed); }
/* Page layout on a phone, styled like Samsung Notes pages: A4 sheets as wide as the screen, square corners,
   no shadow, a thin grey gap between pages, and a "2 / 5" bubble while scrolling */
.device.is-mobile .app.app .canvas.pages-view {
  --sn-gap: #e4e4e6;
  --sn-gap: color-mix(in srgb, var(--paper-text) 11%, var(--paper));
  padding: 0 0 20px; background: var(--sn-gap);
}
.device.is-mobile .app.app .canvas.pages-view .canvas-stack { gap: 8px; align-items: stretch; transform: none; }
.device.is-mobile .app.app .canvas.pages-view .canvas-page-wrap,
.device.is-mobile .app.app .canvas.pages-view .canvas-page-wrap.orientation-landscape { width: 100%; max-width: none; flex: none; gap: 0; }
.device.is-mobile .app.app .canvas.pages-view .page-meta { display: none; }
.device.is-mobile .app.app .canvas.pages-view .canvas-page.canvas-page {
  width: 100%; max-width: none; box-sizing: border-box; min-height: auto; aspect-ratio: 210 / 297;
  padding: 28px 22px; border: none; border-radius: 0; box-shadow: none; outline-offset: -8px; background: var(--paper);
}
.device.is-mobile .app.app .canvas.pages-view .canvas-page-wrap.orientation-landscape .canvas-page.canvas-page { aspect-ratio: 297 / 210; }
.device.is-mobile .app.app .canvas.pages-view .canvas-page.canvas-page.margins-narrow { padding: 16px 14px; }
.device.is-mobile .app.app .canvas.pages-view .canvas-page.canvas-page.margins-wide { padding: 40px 36px; }
.device.is-mobile .app.app .canvas.pages-view .canvas-page.is-current { box-shadow: none; border: none; }
.device.is-mobile .app.app .canvas.pages-view .canvas-rule { display: none; }
.device.is-mobile .app.app .canvas.pages-view .canvas-title { font-size: 24px; }
.device.is-mobile .app.app .canvas.pages-view .canvas-input { font-size: 16px; min-height: 0; }
.device.is-mobile .app.app .canvas.pages-view .new-page-row { display: flex; max-width: none; margin: 16px 0 0; }
.device.is-mobile .app.app .canvas.pages-view .new-page-btn {
  width: 44px; height: 44px; padding: 0; justify-content: center; border-radius: 50%; font-size: 0; gap: 0;
  border: none; background: var(--paper); color: var(--paper-text); box-shadow: 0 1px 3px rgba(0, 0, 0, 0.18);
}
.device.is-mobile .app.app .canvas.pages-view .new-page-btn svg { width: 22px; height: 22px; }
.sn-page-hud { position: sticky; top: 12px; left: 0; height: 0; z-index: 6; align-self: center; pointer-events: none; }
.sn-page-hud span {
  display: inline-block; transform: translateX(-50%); position: relative; left: 50%;
  padding: 5px 12px; border-radius: 14px; background: rgba(48, 48, 50, 0.94); color: #fff; box-shadow: 0 1px 4px rgba(0, 0, 0, 0.3);
  font: 500 13px/1.2 var(--font-ui, system-ui), sans-serif; font-variant-numeric: tabular-nums; white-space: nowrap;
  opacity: 0; transition: opacity 0.25s ease;
}
.sn-page-hud.on span { opacity: 1; transition-duration: 0.1s; }
:where(.device.is-mobile) .m-format-step { font-size: 20px; font-weight: 500; line-height: 20px; display: inline-flex; align-items: flex-start; gap: 1px; }
/* Find & Replace panel (desktop + mobile) */
.find-panel { display: flex; flex-direction: column; gap: 6px; padding: 8px 12px; background: var(--panel); color: var(--text); border-bottom: 1px solid var(--border); flex-shrink: 0; }
.find-row { display: flex; align-items: center; gap: 6px; min-width: 0; }
.find-row input { flex: 1; min-width: 0; height: 32px; padding: 0 10px; font: inherit; font-size: 14px; color: var(--text); background: var(--bg); border: 1px solid var(--border); border-radius: 6px; }
.find-row button { display: inline-flex; align-items: center; justify-content: center; min-width: 32px; height: 32px; padding: 0 6px; color: inherit; background: transparent; border: 1px solid transparent; border-radius: 6px; cursor: pointer; font: inherit; font-size: 13px; white-space: nowrap; }
.find-row button:hover:not(:disabled) { background: var(--hover, rgba(127,127,127,0.15)); }
.find-row button:disabled { opacity: 0.4; cursor: default; }
.find-toggle.on { border-color: currentColor; background: rgba(127,127,127,0.18); }
.find-text-btn { border-color: var(--border) !important; padding: 0 12px !important; }
.find-count { font-size: 12.5px; color: var(--text-muted); white-space: nowrap; min-width: 4.5em; text-align: right; }
:where(.device.is-mobile) .find-panel { order: 2; }
:where(.device.is-mobile) .find-row button { min-width: 40px; height: 40px; }
:where(.device.is-mobile) .find-row input { height: 40px; font-size: 16px; }
::highlight(ws-find) { background-color: #ffe066; color: #000; }
::highlight(ws-find-current) { background-color: #ff9632; color: #000; }
.dlg-message { white-space: pre-line; }
.canvas-input img { max-width: 100%; height: auto; }
.canvas-input table.doc-table { max-width: 100%; }
/* diary: text on the dotted cover */
:where(.device.is-mobile) .app.diary .m-tab,
:where(.device.is-mobile) .app.diary .m-switch-label,
:where(.device.is-mobile) .app.diary .m-chip { color: rgba(253, 243, 236, 0.9); }
:where(.device.is-mobile) .app.diary .m-tab.on { color: #fdf3ec; border-bottom-color: #fdf3ec; }
:where(.device.is-mobile) .app.diary .m-tabs { border-bottom-color: rgba(253, 243, 236, 0.35); }
:where(.device.is-mobile) .app.diary .m-chip { border-color: rgba(253, 243, 236, 0.35); background: rgba(52, 32, 28, 0.6); }
:where(.device.is-mobile) .app.diary .m-tab,
:where(.device.is-mobile) .app.diary .m-switch-label { text-shadow: 0 1px 3px rgba(40, 20, 16, 0.6); }
:where(.device.is-mobile) .app.diary .m-chip.on { background: #fffaf4; border-color: #fffaf4; color: #5a3d36; box-shadow: none; }
:where(.device.is-mobile) .app.diary .m-chip-count { background: rgba(253, 243, 236, 0.2); color: #fdf3ec; }
:where(.device.is-mobile) .app.diary .m-chip.on .m-chip-count { background: rgba(143, 90, 74, 0.16); color: #8f5a4a; }
:where(.device.is-mobile) .app.diary .m-switch-track { background: rgba(253, 243, 236, 0.35); }
:where(.device.is-mobile) .app.diary .m-switch.on .m-switch-track { background: #fffaf4; }
:where(.device.is-mobile) .app.diary .m-switch.on .m-switch-thumb { background: var(--accent); }
:where(.device.is-mobile) .app.diary .m-folders-title,
:where(.device.is-mobile) .app.diary .m-back,
:where(.device.is-mobile) .app.diary .m-section-label { color: #fdf3ec; }
:where(.device.is-mobile) .app.diary .m-search { background: #fffaf4; }
:where(.device.is-mobile) .app.diary .note-card-caption { font-family: var(--font-hand); font-size: 19px; }
/* editor: one surface family, driven entirely by the active theme's tokens */
:where(.device.is-mobile) .app.app .editor-layout { background: var(--paper); background-image: none; height: 100%; }
:where(.device.is-mobile) .word-topbar,
:where(.device.is-mobile) .canvas-status,
:where(.device.is-mobile) .new-page-row,
:where(.device.is-mobile) .page-meta,
:where(.device.is-mobile) .zoom-control { display: none; }
:where(.device.is-mobile) .word-ribbon { display: none; background: var(--panel); border-bottom: 1px solid var(--border); }
:where(.device.is-mobile) .word-ribbon.m-open { display: block; max-height: min(42vh, 320px); overflow: auto; order: 2; }
:where(.device.is-mobile) .word-ribbon-tab,
:where(.device.is-mobile) .ribbon-collapse-toggle { height: 44px; }
:where(.device.is-mobile) .ribbon-collapse-toggle { width: 44px; }
:where(.device.is-mobile) .word-ribbon-body { min-height: 0; }
:where(.device.is-mobile) .note-card-star::before,
:where(.device.is-mobile) .note-card-restore::before,
:where(.device.is-mobile) .note-card-delete::before { content: ""; position: absolute; inset: -4px; }
:where(.device.is-mobile) .m-chip::before { content: ""; position: absolute; inset: -2px 0; }
:where(.device.is-mobile) .m-chip { position: relative; }
/* header */
:where(.device.is-mobile) .m-word-bar {
    display: block; order: 1; flex-shrink: 0; position: relative; z-index: 30;
    background: var(--panel); color: var(--text); border-bottom: 1px solid var(--border);
    padding: max(10px, var(--safe-top, env(safe-area-inset-top))) 6px 4px;
    font-family: var(--font-ui);
  }
:where(.device.is-mobile) .m-word-title {
    text-align: center; font-size: 15px; font-weight: 600; line-height: 22px; padding: 0 56px;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis; color: var(--text);
  }
:where(.device.is-mobile) .app.diary .m-word-title { font-family: var(--font-hand); font-size: 22px; font-weight: 700; line-height: 26px; }
:where(.device.is-mobile) .m-word-row { display: flex; align-items: center; gap: 0; margin-top: 2px; }
:where(.device.is-mobile) .m-word-spacer { flex: 1; }
:where(.device.is-mobile) .m-word-btn {
    width: 46px; height: 46px; border: none; border-radius: 50%; background: transparent; color: var(--text);
    display: flex; align-items: center; justify-content: center; cursor: pointer; flex: none;
  }
:where(.device.is-mobile) .m-word-row > .m-word-btn:first-child { color: var(--purple-light); }
:where(.device.is-mobile) .m-word-btn:active { background: var(--pressed); }
:where(.device.is-mobile) .m-word-btn.on { background: var(--accent-soft-strong); color: var(--purple-light); }
:where(.device.is-mobile) .m-word-btn svg { stroke-width: 1.7; }
:where(.device.is-mobile) .m-word-more-wrap { position: relative; flex: none; }
:where(.device.is-mobile) .m-word-menu {
    position: absolute; top: 48px; right: 2px; min-width: 214px; padding: 6px;
    background: var(--menu-bg); color: var(--text); border: 1px solid var(--border-strong);
    border-radius: 12px; box-shadow: var(--shadow-lg); display: flex; flex-direction: column; z-index: 40;
  }
:where(.device.is-mobile) .m-word-menu button {
    display: flex; align-items: center; gap: 12px; min-height: 44px; padding: 0 12px;
    border: none; border-radius: 8px; background: transparent; color: inherit; font: inherit; font-size: 15px; cursor: pointer; text-align: left;
  }
:where(.device.is-mobile) .m-word-menu button:active { background: var(--pressed); }
:where(.device.is-mobile) .m-word-find {
    display: flex; align-items: center; gap: 8px; margin: 6px 6px 4px; padding: 0 6px 0 12px;
    height: 40px; border-radius: 10px; background: var(--field); border: 1px solid var(--border); color: var(--text-muted);
  }
:where(.device.is-mobile) .m-word-find input { flex: 1; min-width: 0; border: none; outline: none; background: transparent; color: var(--text); font: inherit; font-size: 16px; }
:where(.device.is-mobile) .m-word-find input::placeholder { color: var(--text-muted); opacity: 0.8; }
:where(.device.is-mobile) .m-word-find button { width: 36px; height: 36px; border: none; border-radius: 50%; background: transparent; color: var(--text-muted); display: flex; align-items: center; justify-content: center; }
/* page: edge-to-edge sheet in the theme's paper colour */
:where(.device.is-mobile) .app.app .canvas { order: 3; padding: 0; background: var(--paper); }
:where(.device.is-mobile) .app.app .canvas-page,
:where(.device.is-mobile) .app.app .canvas-page.margins-narrow,
:where(.device.is-mobile) .app.app .canvas-page.margins-wide {
    padding: 20px 18px 48px; border-radius: 0; box-shadow: none; border: none; max-width: 100%; min-height: 0; background: var(--paper);
  }
:where(.device.is-mobile) .app.app .canvas-page::before,
:where(.device.is-mobile) .app.app .canvas-page::after { display: none; }
:where(.device.is-mobile) .app.app .canvas-title { font-size: 26px; color: var(--paper-text); }
:where(.device.is-mobile) .app.diary .canvas-title { font-size: 36px; }
:where(.device.is-mobile) .app.app .canvas-input { font-size: 17px; min-height: 60vh; color: var(--paper-text); caret-color: var(--accent); }
:where(.device.is-mobile) .app.app .canvas-input ::selection,
:where(.device.is-mobile) .app.app .canvas-input::selection { background: var(--accent-soft-strong); }
:where(.device.is-mobile) .toast { bottom: calc(76px + env(safe-area-inset-bottom)); }
/* bottom format bar */
:where(.device.is-mobile) .m-format {
    order: 4; display: flex; align-items: stretch; flex-shrink: 0; margin: 0;
    padding: 4px 0 calc(4px + env(safe-area-inset-bottom));
    background: var(--panel); color: var(--text); border-top: 1px solid var(--border);
  }
:where(.device.is-mobile) .m-format-scroll { display: flex; align-items: center; flex: 1; min-width: 0; overflow-x: auto; scrollbar-width: none; padding: 0 4px; }
:where(.device.is-mobile) .m-format-scroll::-webkit-scrollbar { display: none; }
:where(.device.is-mobile) .m-format button,
:where(.device.is-mobile) .m-format-color {
    flex: 1 0 46px; height: 44px; border: none; border-radius: 10px; background: transparent; color: var(--text);
    display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 2px; cursor: pointer; position: relative;
  }
:where(.device.is-mobile) .m-format button:active,
:where(.device.is-mobile) .m-format-color:active { background: var(--pressed); }
:where(.device.is-mobile) .m-format button.on { background: var(--accent-soft-strong); color: var(--purple-light); }
:where(.device.is-mobile) .m-format .m-format-accent svg { color: var(--purple-light); }
:where(.device.is-mobile) .m-format-A { font-size: 22px; line-height: 20px; font-weight: 500; }
:where(.device.is-mobile) .m-format-swatch { display: block; width: 24px; height: 4px; border-radius: 2px; box-shadow: 0 0 0 1px var(--border-strong); }
:where(.device.is-mobile) .m-format-color input { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; cursor: pointer; padding: 0; border: 0; }
:where(.device.is-mobile) .m-format .m-format-expand { flex: 0 0 44px; margin: 0 2px 0 4px; border-left: 1px solid var(--border-strong); border-radius: 0 10px 10px 0; color: var(--purple-light); }
:where(.device.is-mobile) .m-format-sep { display: none; }

/* ============ POLISH: list view, selection bar, ribbon, motion ============ */
/* list view: a proper row (title + one-line preview on the left, date and actions on the right) */
.device:not(.is-mobile) .card-grid.list { gap: 8px; max-width: 920px; }
.device:not(.is-mobile) .card-grid.list .note-card {
  display: grid; grid-template-columns: auto minmax(0, 1fr) auto auto auto; grid-template-rows: auto auto;
  align-items: center; column-gap: 0; row-gap: 2px; padding: 12px 14px 12px 16px;
  background: var(--panel); border: 1px solid var(--border); border-left: 3px solid var(--note-accent, var(--accent));
  border-radius: 12px; transition: box-shadow 0.15s ease, transform 0.15s ease, border-color 0.15s ease;
}
.device:not(.is-mobile) .card-grid.list .note-card:hover { background: var(--panel); box-shadow: var(--shadow-md); transform: translateY(-1px); }
.device:not(.is-mobile) .card-grid.list .note-card.selected { border-color: var(--accent); box-shadow: 0 0 0 2px var(--ring, rgba(99, 102, 241, 0.3)); }
.device:not(.is-mobile) .card-grid.list .note-card-thumb {
  grid-column: 2; grid-row: 2; width: auto; height: auto; min-height: 0; aspect-ratio: auto; padding: 0;
  background: none; border: none; box-shadow: none; transform: none; overflow: hidden;
}
.device:not(.is-mobile) .card-grid.list .note-card-thumb::before,
.device:not(.is-mobile) .card-grid.list .note-card-thumb::after { display: none; }
.device:not(.is-mobile) .card-grid.list .note-card-snippet {
  display: block; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  font-size: 12.5px; line-height: 1.4; color: var(--text-muted); font-family: inherit;
}
.device:not(.is-mobile) .card-grid.list .note-card-caption { grid-column: 2; grid-row: 1; justify-self: start; max-width: 100%; text-align: left; font-size: 14.5px; color: var(--text); }
.device:not(.is-mobile) .card-grid.list .note-card-date { display: block; grid-column: 3; grid-row: 1 / 3; margin-left: 16px; text-align: right; white-space: nowrap; font-size: 12px; color: var(--text-muted); }
.device:not(.is-mobile) .card-grid.list .note-card-star,
.device:not(.is-mobile) .card-grid.list .note-card-restore { position: static; grid-column: 4; grid-row: 1 / 3; margin-left: 10px; }
.device:not(.is-mobile) .card-grid.list .note-card-select,
.device:not(.is-mobile) .card-grid.list .note-card-delete { position: static; grid-column: 5; grid-row: 1 / 3; margin-left: 8px; }
.device:not(.is-mobile) .card-grid.list .select-check { position: static; grid-column: 1; grid-row: 1 / 3; margin-right: 12px; }

/* selection bar: follows the theme instead of a fixed black bar */
.device .app .selection-topbar { background: var(--panel); color: var(--text); border: 1px solid var(--border); }
.device .app .selection-cancel, .device .app .selection-action { color: var(--text); }
.device .app .selection-cancel:hover, .device .app .selection-action:hover:not(:disabled) { background: var(--accent-soft, rgba(99, 102, 241, 0.12)); color: var(--accent); }
.device .app .selection-action:disabled:hover { background: transparent; color: var(--text); }
.device .app .selection-action.danger:hover:not(:disabled) { background: rgba(239, 68, 68, 0.12); color: #ef4444; }
.device .app .selection-action.select-all.on { color: var(--accent); }

/* ribbon: visible, themed scroll when the window is narrower than the ribbon */
.word-ribbon-body, .word-ribbon-tabs { scrollbar-width: thin; scrollbar-color: var(--border-strong) transparent; }
.word-ribbon-body::-webkit-scrollbar, .word-ribbon-tabs::-webkit-scrollbar { height: 6px; }
.word-ribbon-body::-webkit-scrollbar-thumb, .word-ribbon-tabs::-webkit-scrollbar-thumb { background: var(--border-strong); border-radius: 6px; }

/* gentle motion between screens and as cards appear */
@keyframes ws-fade { from { opacity: 0; } to { opacity: 1; } }
@keyframes ws-rise { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: none; } }
.home-layout, .editor-layout { animation: ws-fade 0.2s ease; }
.note-card { animation: ws-rise 0.24s ease backwards; }
.swipe-wrap:nth-child(2) .note-card { animation-delay: 0.03s; } .swipe-wrap:nth-child(3) .note-card { animation-delay: 0.06s; }
.swipe-wrap:nth-child(4) .note-card { animation-delay: 0.09s; } .swipe-wrap:nth-child(n+5) .note-card { animation-delay: 0.12s; }
@media (prefers-reduced-motion: reduce) { .home-layout, .editor-layout, .note-card { animation: none; } .note-card { transition: none; } }


/* ============ PHONE: FOLDERS PAGE (compact quick views + one tidy list) ============ */
.mf-head-tools { display: flex; align-items: center; gap: 8px; }
.device.is-mobile .mf-head-tools .m-pill-btn { height: 40px; min-width: 40px; padding: 0 16px; justify-content: center; }
.device.is-mobile .mf-head-tools .mf-add { padding: 0; width: 40px; background: var(--accent); border-color: transparent; color: #fff; }
.device.is-mobile .mf-head-tools .m-pill-btn[aria-pressed="true"] { background: var(--accent-soft, rgba(99, 102, 241, 0.14)); color: var(--accent); }
.mf-quick { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
.mf-quick-item:last-child:nth-child(odd) { grid-column: 1 / -1; }
.mf-tile {
  width: 100%; min-height: 54px; display: flex; align-items: center; gap: 10px; padding: 0 14px;
  background: var(--panel); color: var(--text); border: 1px solid var(--border); border-radius: 14px;
  font: inherit; text-align: left; cursor: pointer; transition: background-color 0.12s ease, transform 0.12s ease;
}
.mf-tile:active { transform: scale(0.98); }
.mf-tile-icon { display: flex; color: var(--accent); flex: none; }
.mf-tile-name { font-size: 14.5px; font-weight: 600; }
.mf-tile-count { margin-left: auto; font-size: 13.5px; color: var(--text-muted); font-variant-numeric: tabular-nums; }
.mf-list { background: var(--panel); border: 1px solid var(--border); border-radius: 16px; overflow: hidden; }
.mf-line { display: flex; align-items: stretch; }
.mf-line + .mf-line { border-top: 1px solid var(--border); }
.mf-row {
  flex: 1; min-width: 0; min-height: 52px; display: flex; align-items: center; gap: 12px; padding: 0 16px;
  background: transparent; border: none; color: var(--text); font: inherit; font-size: 15.5px; text-align: left; cursor: pointer;
}
.mf-row:active { background: var(--accent-soft, rgba(99, 102, 241, 0.1)); }
.mf-name { flex: 1; min-width: 0; font-weight: 550; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.mf-count { font-size: 14px; color: var(--text-muted); font-variant-numeric: tabular-nums; }
.mf-chevron { color: var(--text-muted); opacity: 0.7; flex: none; }
.mf-del { width: 54px; display: flex; align-items: center; justify-content: center; border: none; border-left: 1px solid var(--border); background: transparent; color: #ef4444; cursor: pointer; }
.mf-del:active { background: rgba(239, 68, 68, 0.12); }
.mf-hint { margin: 2px 6px 0; font-size: 12.5px; color: var(--text-muted); }
.app.diary .mf-tile, .app.diary .mf-list, .app.diary .mf-row { color: #5a3d36; }
.app.diary .mf-tile, .app.diary .mf-list { background: #fffaf4; border-color: rgba(107, 66, 58, 0.22); }
.app.diary .mf-tile-count, .app.diary .mf-count, .app.diary .mf-chevron { color: rgba(90, 61, 54, 0.7); }
.app.diary .mf-tile-icon { color: #8f5a4a; }
.app.diary .mf-hint { color: rgba(253, 243, 236, 0.85); }


/* ============ DESKTOP SIDEBAR: simpler folders section ============ */
.rail:not(.collapsed) .folders-header { min-height: 30px; margin-top: 2px; }
.rail:not(.collapsed) .folders-header .rail-nav-icon { display: none; }
.rail:not(.collapsed) .folders-header .rail-nav-label { font-size: 11px; font-weight: 650; letter-spacing: 0.08em; text-transform: uppercase; color: var(--text-muted); }
.rail:not(.collapsed) .folders-header:hover .rail-nav-label { color: var(--text); }
.folders-header .folder-add-btn { margin-left: auto; width: 24px; height: 24px; border-radius: 8px; display: flex; align-items: center; justify-content: center; border: none; background: var(--accent-soft, rgba(99, 102, 241, 0.14)); color: var(--accent); cursor: pointer; opacity: 1; transition: background-color 0.12s ease, color 0.12s ease; }
.folders-header .folder-add-btn:hover { background: var(--accent); color: #fff; }
.app.diary .folders-header .folder-add-btn { background: rgba(143, 90, 74, 0.16); color: #8f5a4a; }
.app.diary .folders-header .folder-add-btn:hover { background: #8f5a4a; color: #fff; }
.rail .folder-item .rail-nav-count { font-size: 12px; opacity: 0.75; }

/* ============ BUNNY (CLOUD) THEME ============
   The painted sky-and-cloud bunny is the backdrop. Palette is sampled from the
   painting itself: sky #5695c1, cloud #efdfd0, lilac shadow #c8bcbc, grass #3e4746,
   with the peach rim-light as the second accent. Anything that holds text sits on
   frosted cream glass so it stays readable over every part of the picture. */
.shell.theme-cloud {
  --vb-bg: #fffaf4; --vb-text: #27415e; --vb-muted: rgba(39, 65, 94, 0.72); --vb-border: rgba(63, 105, 150, 0.24);
  --vb-seg: rgba(63, 105, 150, 0.1); --vb-accent: #3b73ad; --stage-bg: #4a86b6; --bezel: #2c4a6b;
  font-family: 'Nunito', 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}

.app.cloud {
  --bg: #5695c1;
  --panel: #fcf7f1;
  --border: rgba(60, 100, 145, 0.16);
  --border-strong: rgba(60, 100, 145, 0.3);
  --text: #27415e;
  --text-muted: rgba(31, 55, 82, 0.84);
  --purple: #5b8fc4;
  --purple-light: #3b6ea8;
  --cyan: #e49a83;
  --paper: #fffaf3;
  --paper-text: #2b3a4d;
  --folder-1: #4f86c0;
  --folder-2: #e8957d;
  --folder-3: #9c8fc4;
  --folder-4: #7c9a62;
  --folder-5: #e0b768;
  --folder-6: #d98aa0;
  --folder-7: #5fa8aa;
  --folder-8: #8793b0;
  --accent: #3b73ad;
  --accent-hover: #2f6199;
  --accent-soft: rgba(59, 115, 173, 0.12);
  --accent-soft-strong: rgba(59, 115, 173, 0.21);
  --ring: rgba(59, 115, 173, 0.38);
  --hover: rgba(39, 65, 94, 0.07);
  --pressed: rgba(39, 65, 94, 0.12);
  --field: rgba(255, 255, 255, 0.7);
  --danger: #d1494c;
  --danger-soft: rgba(209, 73, 76, 0.12);
  --success: #4c8a5a;
  --warning: #b3802c;
  --menu-bg: #fffaf4;
  --glass: rgba(255, 250, 244, 0.88);
  --glass-text: #27415e;
  --bar-bg: #27415e;
  --bar-text: #f7efe5;
  --shadow-sm: 0 1px 2px rgba(30, 62, 100, 0.12);
  --shadow-md: 0 8px 20px -6px rgba(30, 62, 100, 0.28), 0 2px 4px rgba(30, 62, 100, 0.08);
  --shadow-lg: 0 22px 48px -10px rgba(24, 52, 88, 0.42), 0 4px 10px rgba(24, 52, 88, 0.12);
  --font-hand: 'Caveat', 'Nunito', cursive;
  --font-app: 'Nunito', 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
  --font-ui: var(--font-app);
  --glass-bg: rgba(255, 250, 244, 0.72);
  --glass-edge: 1px solid rgba(255, 255, 255, 0.7);
  --glass-blur: blur(18px) saturate(1.2);
  color-scheme: light;
  position: relative;
  isolation: isolate;
  background-color: #5695c1;
}

/* the painting: a pre-blurred copy fills the whole window, the sharp copy sits on top at full height */
.app.cloud::before,
.app.cloud::after {
  content: '';
  position: absolute;
  top: 0;
  height: 100%;
  pointer-events: none;
}
.app.cloud::before {
  left: 0;
  width: 100%;
  z-index: -2;
  background: #5695c1 url(${cloudBgSoft}) center / cover no-repeat;
}
.app.cloud::after {
  left: 50%;
  width: 100%;
  min-width: 100%;
  z-index: -1;
  transform: translateX(-50%);
  background: url(${cloudBg}) center bottom / cover no-repeat;
}
/* on a wide window the painting keeps its shape and melts into the soft copy at both sides */
.device.is-desktop .app.cloud::after {
  width: auto;
  min-width: 0;
  aspect-ratio: 554 / 1200;
  -webkit-mask-image: linear-gradient(90deg, transparent 0, #000 22%, #000 78%, transparent 100%);
  mask-image: linear-gradient(90deg, transparent 0, #000 22%, #000 78%, transparent 100%);
}

.app.cloud ::selection { background: rgba(229, 154, 131, 0.38); }
.app.cloud :focus-visible { outline-color: var(--accent); }

/* ---- frosted surfaces ---- */
.app.cloud .rail,
.app.cloud .word-topbar,
.app.cloud .word-ribbon,
.app.cloud .find-panel {
  background: var(--glass-bg);
  -webkit-backdrop-filter: var(--glass-blur);
  backdrop-filter: var(--glass-blur);
  border-color: rgba(255, 255, 255, 0.7);
  box-shadow: 0 10px 30px -12px rgba(24, 52, 88, 0.45);
}
.app.cloud .word-topbar,
.app.cloud .word-ribbon { box-shadow: 0 6px 20px -12px rgba(24, 52, 88, 0.4); }
.app.cloud .rail-edge-toggle { background: #fffaf4; border-color: var(--border-strong); }

.app.cloud .home-main {
  background: rgba(255, 250, 244, 0.42);
  -webkit-backdrop-filter: blur(3px) saturate(1.1);
  backdrop-filter: blur(3px) saturate(1.1);
  border: var(--glass-edge);
  border-radius: 24px;
  padding: 18px 22px 22px;
  box-shadow: 0 10px 30px -12px rgba(24, 52, 88, 0.45);
}

/* sparkle after the page title, like the stars in the painting */
.app.cloud .home-title { font-family: var(--font-hand); font-size: 38px; font-weight: 700; letter-spacing: 0; color: #1f3752; }
.app.cloud .home-title::after { content: '\\2726'; margin-left: 10px; font-family: var(--font-app); font-size: 24px; color: #e8957d; vertical-align: 8px; }
.app.cloud .rail-profile-name { font-weight: 800; }
.app.cloud .folders-header .rail-nav-label { color: #2c4866; }
.app.cloud .rail-avatar { background: linear-gradient(135deg, #6aa6d4, #3b73ad); color: #fff; }
.app.cloud .rail-nav-item.active { background: #fffaf4; color: #2a5f96; font-weight: 700; box-shadow: 0 3px 10px -4px rgba(24, 52, 88, 0.45); }
.app.cloud .rail-nav-item.active .rail-nav-count { color: #2a5f96; opacity: 1; }
.app.cloud .rail-nav-item:hover { background: var(--hover); }
.app.cloud .theme-toggle { background: rgba(255, 250, 244, 0.7); border: 1px solid rgba(255, 255, 255, 0.85); }
.app.cloud .theme-toggle:hover { background: #fffaf4; }
.app.cloud .theme-toggle .rail-nav-icon { color: #c9694e; }

.app.cloud .topbar-btn,
.app.cloud .search-bar {
  background: rgba(255, 252, 248, 0.9);
  border-color: rgba(60, 100, 145, 0.22);
  color: var(--text);
  box-shadow: 0 2px 6px rgba(30, 62, 100, 0.1);
}
.app.cloud .topbar-btn:hover { background: #ffffff; }
.app.cloud .topbar-btn.primary,
.app.cloud .topbar-btn.active { background: var(--accent); border-color: var(--accent); color: #fff; }
.app.cloud .breadcrumb,
.app.cloud .sort-label,
.app.cloud .sort-dir,
.app.cloud .breadcrumb-link,
.app.cloud .breadcrumb-sep,
.app.cloud .empty-state { color: #1f3752; }
.app.cloud .sort-divider { color: rgba(31, 55, 82, 0.4); }
.app.cloud .breadcrumb-current { color: #14283f; font-weight: 700; }
.app.cloud .empty-state-title { color: var(--text); }

/* note cards: little cream sheets with a peach pin-stripe, lifting on hover */
.app.cloud .note-card-thumb {
  background: rgba(255, 251, 246, 0.94);
  border: 1px solid rgba(255, 255, 255, 0.85);
  border-radius: 18px;
  box-shadow: 0 12px 24px -12px rgba(24, 52, 88, 0.5), 0 2px 4px rgba(24, 52, 88, 0.08);
}
.app.cloud .note-card:hover .note-card-thumb,
.app.cloud .note-card.selected .note-card-thumb {
  transform: translateY(-3px);
  border-color: rgba(229, 154, 131, 0.8);
  box-shadow: 0 18px 30px -12px rgba(24, 52, 88, 0.55), 0 2px 4px rgba(24, 52, 88, 0.08);
}
.app.cloud .note-card-caption { color: #14283f; font-weight: 700; }
.app.cloud .note-card-date { color: #1f3752; font-weight: 600; }
.app.cloud .note-card-snippet { color: #3b4c61; }

.app.cloud .fab-new-note {
  background: linear-gradient(135deg, #3f7db7, #2c5f96);
  border: 1px solid rgba(255, 255, 255, 0.45);
  color: #fff;
  box-shadow: 0 12px 26px -8px rgba(24, 52, 88, 0.65);
}
.app.cloud .fab-new-note:hover { background: linear-gradient(135deg, #4a88c2, #346ba3); }
.app.cloud .kebab-dropdown,
.app.cloud .card-submenu { background: var(--menu-bg); color: var(--text); border-color: var(--border-strong); box-shadow: var(--shadow-lg); }

/* ---- editor: the page floats over the painting ---- */
.app.cloud .editor-layout,
.app.cloud .canvas,
.app.cloud .canvas.pages-view { background: transparent; }
.app.cloud .canvas-page {
  background: var(--paper);
  border: 1px solid rgba(255, 255, 255, 0.9);
  border-radius: 18px;
  box-shadow: 0 22px 50px -14px rgba(20, 46, 80, 0.55), 0 3px 8px rgba(20, 46, 80, 0.1);
}
.app.cloud .canvas-page.is-current { border-color: #fff; box-shadow: 0 22px 50px -14px rgba(20, 46, 80, 0.55), 0 0 0 3px rgba(229, 154, 131, 0.55); }
.app.cloud .canvas-title { font-family: var(--font-hand); font-size: 40px; font-weight: 700; color: #1f3752; }

/* text that sits on the painting rather than on the page gets its own frosted strip */
.app.cloud .page-meta,
.app.cloud .canvas-status {
  color: var(--text-muted);
  background: rgba(255, 250, 244, 0.78);
  -webkit-backdrop-filter: blur(12px);
  backdrop-filter: blur(12px);
  border: var(--glass-edge);
  border-radius: 12px;
  padding: 5px 12px;
  box-shadow: 0 6px 16px -10px rgba(24, 52, 88, 0.5);
}
.app.cloud .canvas-status { padding: 8px 14px; margin-top: 12px; }
.app.cloud .canvas-status-sep { background: var(--border-strong); }
.app.cloud .canvas-status-btn.active { background: var(--accent-soft-strong); color: var(--accent); }
.app.cloud .zoom-slider { accent-color: var(--accent); }
.app.cloud .new-page-btn {
  color: var(--text);
  background: rgba(255, 250, 244, 0.78);
  border-color: rgba(255, 255, 255, 0.75);
}
.app.cloud .new-page-btn:hover { background: #fffaf4; border-color: #e49a83; color: #b4573d; }
.app.cloud .word-ribbon-tab.active { color: var(--accent); border-bottom-color: #e49a83; }
.app.cloud .word-ribbon-tab-file,
.app.cloud .word-share-btn,
.app.cloud .word-topbar-avatar { background: var(--accent); }
.app.cloud .word-ribbon-tab-file:hover { background: var(--accent-hover); }

/* ---- phone layout ---- */
.device.is-mobile .app.cloud .home-main {
  background: transparent;
  -webkit-backdrop-filter: none;
  backdrop-filter: none;
  border: none;
  border-radius: 0;
  box-shadow: none;
  padding: max(8px, var(--safe-top, env(safe-area-inset-top))) 16px calc(100px + env(safe-area-inset-bottom));
}
/* tabs become a frosted segmented control */
.device.is-mobile .app.cloud .m-tabs {
  gap: 4px;
  padding: 4px;
  border-bottom: none;
  border-radius: 16px;
  background: rgba(255, 250, 244, 0.6);
  border: var(--glass-edge);
  -webkit-backdrop-filter: blur(12px);
  backdrop-filter: blur(12px);
  box-shadow: 0 6px 16px -10px rgba(24, 52, 88, 0.5);
}
.device.is-mobile .app.cloud .m-tab { height: 40px; margin: 0; border: none; border-radius: 12px; color: var(--text-muted); font-weight: 700; }
.device.is-mobile .app.cloud .m-tab.on { background: #fffaf4; color: var(--accent); box-shadow: 0 2px 8px rgba(24, 52, 88, 0.18); }
.device.is-mobile .app.cloud .m-icon-btn { background: #fffaf4; border-color: rgba(255, 255, 255, 0.8); box-shadow: 0 4px 12px -4px rgba(24, 52, 88, 0.4); }
.device.is-mobile .app.cloud .m-search { background: rgba(255, 252, 248, 0.92); border-color: rgba(255, 255, 255, 0.85); box-shadow: 0 4px 12px -6px rgba(24, 52, 88, 0.4); }
.device.is-mobile .app.cloud .m-switch {
  padding: 0 12px;
  border-radius: 12px;
  background: rgba(255, 250, 244, 0.72);
  border: var(--glass-edge);
  -webkit-backdrop-filter: blur(10px);
  backdrop-filter: blur(10px);
}
.device.is-mobile .app.cloud .m-switch-label { color: var(--text); }
.device.is-mobile .app.cloud .m-switch-track { background: rgba(39, 65, 94, 0.28); }
.device.is-mobile .app.cloud .m-switch.on .m-switch-track { background: var(--accent); }
.device.is-mobile .app.cloud .m-chip {
  background: rgba(255, 250, 244, 0.8);
  border-color: rgba(255, 255, 255, 0.85);
  color: var(--text);
  box-shadow: 0 3px 8px -4px rgba(24, 52, 88, 0.4);
}
.device.is-mobile .app.cloud .m-chip.on { background: #1f3752; border-color: #1f3752; color: #fff; box-shadow: 0 6px 14px -6px rgba(14, 32, 56, 0.8); }
.device.is-mobile .app.cloud .m-chip-add { background: rgba(255, 250, 244, 0.55); border-style: dashed; border-color: rgba(39, 65, 94, 0.4); color: var(--text); box-shadow: none; }
.device.is-mobile .app.cloud .note-card,
.device.is-mobile .app.cloud .card-grid.list .note-card {
  background: rgba(255, 251, 246, 0.9);
  -webkit-backdrop-filter: blur(8px);
  backdrop-filter: blur(8px);
  border: 1px solid rgba(255, 255, 255, 0.85);
  border-radius: 18px;
  box-shadow: 0 10px 22px -12px rgba(24, 52, 88, 0.55);
}
.device.is-mobile .app.cloud .note-card.selected { border-color: var(--accent); box-shadow: 0 0 0 3px var(--ring); }
.device.is-mobile .app.cloud .note-card-caption { font-size: 16.5px; font-weight: 700; color: var(--text); }
.device.is-mobile .app.cloud .note-card-star.on { background: rgba(229, 154, 131, 0.25); }
.device.is-mobile .app.cloud .empty-state { color: var(--text); background: rgba(255, 250, 244, 0.72); border-radius: 20px; margin: 8px 0; }

/* folders screen */
.device.is-mobile .app.cloud .m-back,
.device.is-mobile .app.cloud .m-folders-title,
.device.is-mobile .app.cloud .m-section-label,
.device.is-mobile .app.cloud .mf-hint { color: var(--text); }
.device.is-mobile .app.cloud .m-folders-head,
.device.is-mobile .app.cloud .m-section-label,
.device.is-mobile .app.cloud .mf-hint {
  background: rgba(255, 250, 244, 0.7);
  -webkit-backdrop-filter: blur(10px);
  backdrop-filter: blur(10px);
  border-radius: 14px;
  padding: 8px 12px;
}
.device.is-mobile .app.cloud .m-folders-title { font-family: var(--font-hand); font-size: 32px; letter-spacing: 0; }
.device.is-mobile .app.cloud .m-folder-item,
.device.is-mobile .app.cloud .mf-tile,
.device.is-mobile .app.cloud .mf-list { background: rgba(255, 251, 246, 0.9); border-color: rgba(255, 255, 255, 0.85); box-shadow: 0 8px 18px -12px rgba(24, 52, 88, 0.5); }

/* editor: frosted bars, and the sheet floats with the painting showing around it */
.device.is-mobile .app.cloud .m-word-bar,
.device.is-mobile .app.cloud .m-format,
.device.is-mobile .app.cloud .word-ribbon.m-open {
  background: var(--glass-bg);
  -webkit-backdrop-filter: var(--glass-blur);
  backdrop-filter: var(--glass-blur);
  border-color: rgba(255, 255, 255, 0.7);
}
.device.is-mobile .app.cloud .canvas { padding: 10px 10px 14px; background: transparent; }
.device.is-mobile .app.cloud .canvas-page,
.device.is-mobile .app.cloud .canvas-page.margins-narrow,
.device.is-mobile .app.cloud .canvas-page.margins-wide {
  border-radius: 20px;
  border: 1px solid rgba(255, 255, 255, 0.9);
  box-shadow: 0 16px 34px -12px rgba(20, 46, 80, 0.55);
}
.device.is-mobile .app.cloud .canvas-title { font-family: var(--font-hand); font-size: 36px; font-weight: 700; color: #1f3752; }
.device.is-mobile .app.cloud .m-word-title { font-family: var(--font-hand); font-size: 24px; font-weight: 700; color: #1f3752; }
.device.is-mobile .app.cloud .m-format button.on,
.device.is-mobile .app.cloud .m-word-btn.on { background: var(--accent-soft-strong); color: var(--accent); }
.device.is-mobile .app.cloud .m-word-row > .m-word-btn:first-child { color: var(--accent); }
.device.is-mobile .app.cloud .m-word-menu { background: var(--menu-bg); }

/* ---- folder pills: one hue per folder, same recipe in every theme ----
   --chip is set inline from the folder's own colour (the theme's --folder-N token), so the
   pills follow the theme palette and stay in step with the colours used elsewhere.
   Resting pill = soft tint + hue border + colour dot; selected pill = deep shade of the hue
   with white text (>= 4.5:1 for every theme colour). */
.device.is-mobile .app {
  --chip-neutral: #8a93a6;
  --chip-base: var(--panel);
  --chip-text: var(--text);
}
.device.is-mobile .app.diary { --chip-base: rgba(52, 32, 28, 0.72); --chip-text: rgba(253, 243, 236, 0.96); }
.device.is-mobile .app.cloud { --chip-base: rgba(255, 250, 244, 0.86); }
.device.is-mobile .app .m-chip:not(.m-chip-add) {
  background: color-mix(in srgb, var(--chip, var(--accent)) 17%, var(--chip-base));
  border-color: color-mix(in srgb, var(--chip, var(--accent)) 46%, var(--chip-base));
  color: var(--chip-text);
  box-shadow: none;
  height: 40px;
  max-width: 72vw;
}
.device.is-mobile .app .m-chip:not(.m-chip-add).on {
  background: color-mix(in srgb, var(--chip, var(--accent)) 50%, #0b1226);
  border-color: color-mix(in srgb, var(--chip, var(--accent)) 50%, #0b1226);
  color: #fff;
  box-shadow: 0 6px 14px -8px color-mix(in srgb, var(--chip, var(--accent)) 70%, #000);
}
.device.is-mobile .app .m-chip-dot {
  flex: none; width: 9px; height: 9px; border-radius: 50%;
  background: var(--chip, var(--accent));
  box-shadow: 0 0 0 1.5px color-mix(in srgb, var(--chip, var(--accent)) 28%, transparent);
}
.device.is-mobile .app .m-chip.on .m-chip-dot { background: #fff; box-shadow: none; }
.device.is-mobile .app .m-chip-label { min-width: 0; overflow: hidden; text-overflow: ellipsis; }
.device.is-mobile .app .m-chip:not(.m-chip-add) .m-chip-count {
  background: color-mix(in srgb, var(--chip, var(--accent)) 28%, transparent);
  color: inherit;
}
.device.is-mobile .app .m-chip:not(.m-chip-add).on .m-chip-count { background: rgba(255, 255, 255, 0.24); color: #fff; }
.device.is-mobile .app .m-chip:focus-visible { outline: 2px solid var(--chip, var(--accent)); outline-offset: 3px; }
.device.is-mobile .app.diary .m-chip:not(.m-chip-add).on {
  background: #fffaf4; border-color: var(--chip, var(--accent)); color: #5a3d36;
  box-shadow: 0 0 0 2px color-mix(in srgb, var(--chip, var(--accent)) 55%, transparent);
}
.device.is-mobile .app.diary .m-chip.on .m-chip-dot { background: var(--chip, var(--accent)); }
.device.is-mobile .app.diary .m-chip:not(.m-chip-add).on .m-chip-count { background: color-mix(in srgb, var(--chip, var(--accent)) 26%, transparent); color: #5a3d36; }
@media (prefers-reduced-motion: reduce) { .device.is-mobile .app .m-chip { transition: none; } .device.is-mobile .app .m-chip:active { transform: none; } }

/* ---- phone editor: ribbon as a bottom sheet above the quick-format bar (like Word mobile) ---- */
.device.is-mobile .word-ribbon.m-open {
  display: flex; flex-direction: column; order: 4; flex: none; max-height: min(46vh, 340px); overflow: hidden;
  border-top: 1px solid var(--border-strong); border-bottom: none; border-radius: 16px 16px 0 0;
  box-shadow: 0 -10px 28px -12px rgba(0, 0, 0, 0.35); position: relative; z-index: 20;
}
.device.is-mobile .word-ribbon.m-open .word-ribbon-tabs { flex: none; display: flex; overflow-x: auto; scrollbar-width: none; scroll-snap-type: x proximity; }
.device.is-mobile .word-ribbon.m-open .word-ribbon-tabs::-webkit-scrollbar { display: none; }
.device.is-mobile .word-ribbon.m-open .word-ribbon-tab { flex: none; padding: 0 14px; scroll-snap-align: start; font-size: 14px; }
.device.is-mobile .word-ribbon.m-open .ribbon-collapse-toggle { order: -1; flex: none; width: 44px; margin: 0; }
.device.is-mobile .word-ribbon.m-open .word-ribbon-body { flex: 1; min-height: 0; overflow: auto; -webkit-overflow-scrolling: touch; padding-bottom: 6px; }
.device.is-mobile .word-ribbon.m-open .ribbon-btn { min-height: 44px; min-width: 44px; }
.device.is-mobile .word-ribbon.m-open .ribbon-group-content-flow { flex-wrap: wrap; }
.device.is-mobile .m-word-title { background: none; border: none; font: inherit; width: 100%; cursor: pointer; }
.device.is-mobile .m-word-title:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; border-radius: 8px; }
.device.is-mobile .m-word-menu { max-height: calc(100dvh - 120px); overflow-y: auto; }


/* ============ PHONE: swipe rows ============ */
.swipe-wrap { display: contents; }
.swipe-act { display: none; }
.device.is-mobile .swipe-wrap { display: block; position: relative; overflow: hidden; border-radius: 16px; }
.device.is-mobile .swipe-wrap .note-card { position: relative; z-index: 1; touch-action: pan-y; transition: translate 0.22s cubic-bezier(0.2, 0.8, 0.2, 1); will-change: translate; }
.device.is-mobile .swipe-act {
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px; position: absolute; top: 0; bottom: 0; width: 92px;
  border: none; color: #fff; font: inherit; font-size: 12px; font-weight: 600; cursor: pointer;
}
.device.is-mobile .swipe-act { visibility: hidden; }
.device.is-mobile .swipe-wrap[data-dir="left"] .swipe-del, .device.is-mobile .swipe-wrap[data-dir="right"] .swipe-fav { visibility: visible; }
.device.is-mobile .swipe-del { right: 0; width: 100%; padding: 0 0 0 calc(100% - 92px); background: #dc2626; transition: background 0.15s ease; }
.device.is-mobile .swipe-del svg { transition: transform 0.15s ease; }
.device.is-mobile .swipe-armed { display: none; text-align: center; line-height: 1.2; }
.device.is-mobile .swipe-wrap[data-armed] .swipe-del { background: #b91c1c; }
.device.is-mobile .swipe-wrap[data-armed] .swipe-del svg { transform: scale(1.3); }
.device.is-mobile .swipe-wrap[data-armed] .swipe-idle { display: none; }
.device.is-mobile .swipe-wrap[data-armed] .swipe-armed { display: block; }
.device.is-mobile .toast.undo-toast { display: flex; align-items: center; gap: 14px; width: min(92vw, 420px); max-width: none; padding: 10px 10px 10px 16px; }
.undo-toast > span { flex: 1; min-width: 0; display: flex; flex-direction: column; }
.undo-toast strong { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-weight: 600; }
.undo-toast small { opacity: 0.8; font-size: 12px; }
.undo-toast button { flex: none; min-height: 40px; padding: 0 16px; border: 1px solid currentColor; border-radius: 10px; background: none; color: inherit; font: inherit; font-weight: 700; cursor: pointer; }
.device.is-mobile .swipe-fav { left: 0; width: 100%; padding: 0 calc(100% - 92px) 0 0; background: #f59e0b; transition: background 0.15s ease; }
.device.is-mobile .swipe-fav svg { transition: transform 0.15s ease; }
.device.is-mobile .swipe-wrap[data-armed] .swipe-fav { background: #d97706; }
.device.is-mobile .swipe-wrap[data-armed] .swipe-fav svg { transform: scale(1.3); }

/* ============ PHONE: slim writing screen (Samsung Notes style) ============ */
.device.is-mobile .app.app .m-word-bar { padding: max(2px, env(safe-area-inset-top)) 4px 2px; }
.device.is-mobile .app.app .m-word-row { margin-top: 0; min-height: 48px; }
.device.is-mobile .app.app .m-word-btn { width: 42px; height: 42px; }
.device.is-mobile .app.app .m-word-title { flex: 1 1 auto; min-width: 0; width: auto; text-align: left; padding: 0 8px; font-size: 16px; line-height: 24px; font-weight: 600; background: none; border: none; cursor: pointer; color: var(--text); font-family: inherit; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.device.is-mobile .app.diary .m-word-title, .device.is-mobile .app.cloud .m-word-title { font-family: var(--font-hand); font-size: 21px; line-height: 26px; }
.device.is-mobile .app.cloud .m-word-title { color: #1f3752; }
.device.is-mobile .app.app .m-word-menu { top: 46px; }
/* more room to write: tighter sheet, smaller in-page title, no accent rule */
.device.is-mobile .app.app .canvas-rule { display: none; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page,
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page.margins-narrow,
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page.margins-wide { padding-top: 12px; padding-left: 16px; padding-right: 16px; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-title { font-size: 22px; line-height: 1.25; margin-bottom: 6px; }
.device.is-mobile .app.diary:not(.pages-view):not(.word-layout) .canvas-title, .device.is-mobile .app.cloud:not(.pages-view):not(.word-layout) .canvas-title { font-size: 28px; }
.device.is-mobile .app.cloud .canvas { padding: 6px 6px 8px; }


/* ============ ENTRIES PAGE ============ */
.view-toggle { display: inline-flex; padding: 3px; gap: 2px; border-radius: 12px; background: var(--accent-soft, rgba(99, 102, 241, 0.1)); border: 1px solid var(--border); }
.view-toggle button { width: 32px; height: 28px; display: flex; align-items: center; justify-content: center; border: none; border-radius: 9px; background: transparent; color: var(--text-muted); cursor: pointer; transition: background-color 0.12s ease, color 0.12s ease; }
.view-toggle button:hover { color: var(--text); }
.view-toggle button.on { background: var(--panel); color: var(--accent); box-shadow: 0 1px 3px rgba(0, 0, 0, 0.18); }
.app.diary .view-toggle { background: rgba(107, 66, 58, 0.12); }
.app.diary .view-toggle button { color: rgba(90, 61, 54, 0.75); }
.app.diary .view-toggle button.on { background: #fffaf4; color: #8f5a4a; }

.home-subrow { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin: 2px 0 14px; }
.home-subtitle { font-size: 13.5px; color: var(--text-muted); font-variant-numeric: tabular-nums; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.app.diary .home-subtitle { color: rgba(253, 243, 236, 0.9); }
.home-subrow .sort-header { margin: 0; }
.device.is-mobile .view-toggle, .device.is-mobile .home-subrow { display: none; }

/* desktop cards: quieter star, ellipsis titles, folder + date underneath, faded preview */
.device:not(.is-mobile) .card-grid:not(.list) .note-card-thumb { position: relative; overflow: hidden; }
.device:not(.is-mobile) .card-grid:not(.list) .note-card-snippet {
  display: -webkit-box; -webkit-box-orient: vertical; -webkit-line-clamp: 7; overflow: hidden; line-height: 1.55;
  -webkit-mask-image: linear-gradient(#000 62%, transparent); mask-image: linear-gradient(#000 62%, transparent);
}
.device:not(.is-mobile) .card-grid:not(.list) .note-card-caption { display: block; width: 100%; max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; text-align: left; }
.device:not(.is-mobile) .card-grid .caption-star { display: none; }
.device:not(.is-mobile) .card-grid:not(.list) .note-card-date { display: none; }
.device:not(.is-mobile) .card-grid:not(.list) .m-card-sub { display: block; margin-top: 3px; font-size: 12px; line-height: 1.3; color: var(--text-muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.app.diary .device:not(.is-mobile) .card-grid:not(.list) .m-card-sub, .device:not(.is-mobile) .app.diary .card-grid:not(.list) .m-card-sub { color: rgba(253, 243, 236, 0.85); }
.device:not(.is-mobile) .card-grid:not(.list) .note-card-star {
  top: 10px; right: 10px; left: auto; width: 28px; height: 28px; border-radius: 50%; display: flex; align-items: center; justify-content: center;
  background: var(--panel); border: 1px solid var(--border); color: var(--text-muted); box-shadow: 0 1px 4px rgba(0, 0, 0, 0.12);
  opacity: 0; transform: scale(0.9); transition: opacity 0.14s ease, transform 0.14s ease, color 0.12s ease; z-index: 3;
}
.device:not(.is-mobile) .card-grid:not(.list) .note-card:hover .note-card-star,
.device:not(.is-mobile) .card-grid:not(.list) .note-card-star:focus-visible,
.device:not(.is-mobile) .card-grid:not(.list) .note-card-star.on { opacity: 1; transform: none; }
.device:not(.is-mobile) .card-grid:not(.list) .note-card-star.on { color: #f59e0b; }
.device:not(.is-mobile) .app:not(.diary) .card-grid:not(.list) .note-card-thumb { border-top: 3px solid var(--note-accent, var(--accent)); }
.device .card-grid .caption-lock { display: inline-flex; vertical-align: middle; margin-left: 6px; }
.device:not(.is-mobile) .card-grid:not(.list) .note-card:hover .note-card-thumb { box-shadow: var(--shadow-md); }

/* phone rows: titles truncate before the button, no double star, room for the New entry button */
.device.is-mobile .card-grid .note-card-caption { display: block; max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.device.is-mobile .card-grid .caption-star { display: none; }
.device.is-mobile .card-grid { padding-bottom: 96px; }


/* ============ delete page + bottom undo/redo ============ */
.page-remove-btn { display: inline-flex; align-items: center; gap: 5px; }
.page-remove-btn:hover, .page-remove-btn:focus-visible { color: var(--danger); background: var(--danger-soft); }
/* touch screens have no hover, so the delete button is always there, just quiet */
@media (hover: none) { .page-remove-btn { opacity: 1; } }
.ribbon-btn:disabled { opacity: 0.4; cursor: default; }
.m-word-menu button.danger { color: var(--danger); }

.status-history { display: flex; align-items: center; gap: 2px; }
.status-history .canvas-status-btn:disabled { opacity: 0.35; cursor: default; background: transparent; }

.m-format-history {
  flex: none; display: flex; align-items: center;
  border-right: 1px solid var(--border);
}
.m-format-history button {
  width: 44px; height: 44px; display: flex; align-items: center; justify-content: center;
  border: none; background: transparent; color: var(--text); cursor: pointer;
}
.m-format-history button:active { background: var(--pressed); }

/* ============ zoom on touch screens ============ */
.canvas { touch-action: pan-x pan-y; }
.zoom-hud {
  position: absolute; top: 14px; left: 50%; transform: translateX(-50%); z-index: 30;
  padding: 6px 14px; border-radius: var(--r-pill, 999px);
  background: var(--text); color: var(--bg); box-shadow: var(--shadow-md);
  font-size: 13px; font-weight: 600; font-variant-numeric: tabular-nums; pointer-events: none;
  animation: zoom-hud-in 0.12s ease-out;
}
@keyframes zoom-hud-in { from { opacity: 0; transform: translate(-50%, -4px); } to { opacity: 1; transform: translateX(-50%); } }
.canvas { position: relative; }

.m-word-menu .m-word-menu-zoom {
  display: flex; align-items: center; justify-content: space-between; gap: 12px; padding: 4px 6px 4px 14px;
}
.m-word-menu .m-word-menu-zoom > span { display: flex; align-items: center; gap: 12px; }
.m-word-menu .m-word-menu-zoom > div { display: flex; align-items: center; gap: 2px; }
.m-word-menu .m-word-menu-zoom button {
  width: 38px; min-width: 0; height: 38px; padding: 0; justify-content: center; border-radius: 10px;
}
.m-word-menu .m-word-menu-zoom button.zoom-reset { width: auto; min-width: 56px; padding: 0 6px; font-size: 13.5px; font-weight: 600; font-variant-numeric: tabular-nums; }
.m-word-menu .m-word-menu-zoom button:disabled { opacity: 0.35; }

/* ============ PHONE EDITOR: slimmer top + friendlier writing surface ============ */
/* The shell already pads for the status bar (and hands children --safe-top: 0px), so the header must not
   add the inset a second time: that doubled the gap above the toolbar. */
.device.is-mobile .app.app .m-word-bar { padding: 0 4px; }
.device.is-mobile .app.app .m-word-row { margin-top: 0; min-height: 44px; }
.device.is-mobile .app.app .m-word-btn { width: 40px; height: 40px; }
.device.is-mobile .app.app .m-word-menu { top: 42px; }
/* the entry's title lives in the page itself, so the bar shows save status instead of repeating it */
.device.is-mobile .app.app .m-word-status {
  flex: 1 1 auto; min-width: 0; height: 40px; display: flex; align-items: center; gap: 7px; padding: 0 8px;
  border: none; background: none; cursor: pointer; text-align: left;
  font: 500 12.5px/1 var(--font-ui); letter-spacing: 0.01em; color: var(--text-muted);
}
.m-word-dot { width: 7px; height: 7px; border-radius: 50%; flex: none; background: var(--success, #34d399); transition: background 0.2s; }
.m-word-dot.unsaved { background: var(--warning, #fbbf24); }
/* the sheet fills the space between the header and the toolbar instead of a fixed 60vh, so a blank page is one big tap target */
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-stack,
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page-wrap { flex: 1 0 auto; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page { display: flex; flex-direction: column; flex: 1 0 auto; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-input { flex: 1 0 auto; min-height: 40vh; }
/* empty page: say where to type */
.device.is-mobile .app.app .canvas-input { position: relative; }
.device.is-mobile .app.app .canvas-input[contenteditable="true"]:empty::before { content: 'Start writing…'; position: absolute; left: 0; top: 0; color: var(--text-muted); opacity: 0.7; pointer-events: none; }
.device.is-mobile .app.app .canvas-input[contenteditable="true"]:has(> br:only-child)::before { content: 'Start writing…'; position: absolute; left: 0; top: 0; color: var(--text-muted); opacity: 0.7; pointer-events: none; }

/* ============ BUTTON FEEDBACK: pressed, switched on, switched off ============ */
.app button { -webkit-tap-highlight-color: transparent; touch-action: manipulation; }
.ribbon-btn, .canvas-status-btn, .word-icon-btn, .style-swatch, .m-format button, .m-format-history button, .m-word-btn {
  transition: background-color 0.12s ease, color 0.12s ease, border-color 0.12s ease, transform 0.08s ease, box-shadow 0.12s ease;
}
/* pressed: the button dips in for a moment */
.ribbon-btn:active:not(:disabled), .canvas-status-btn:active:not(:disabled), .word-icon-btn:active:not(:disabled),
.style-swatch:active, .m-format button:active:not(:disabled), .m-format-history button:active:not(:disabled), .m-word-btn:active:not(:disabled) {
  transform: scale(0.92);
  background: var(--pressed);
}
/* on: bold / italic / lists / alignment that apply to the text under the cursor */
.ribbon-btn.on, .ribbon-btn[aria-pressed="true"] {
  background: var(--accent-soft-strong);
  color: var(--accent);
  border-color: color-mix(in srgb, var(--accent) 50%, transparent);
  box-shadow: inset 0 -2px 0 var(--accent);
}
.ribbon-btn.on:hover, .ribbon-btn[aria-pressed="true"]:hover { background: var(--accent-soft-strong); }
.m-format button.on { background: var(--accent-soft-strong); color: var(--accent); box-shadow: inset 0 -2px 0 var(--accent); }
/* off: nothing to do, so the button turns light grey and stops reacting (Undo / Redo, Cut / Copy ...) */
.ribbon-btn:disabled, .canvas-status-btn:disabled, .m-format-history button:disabled, .m-format button:disabled, .word-icon-btn:disabled {
  opacity: 1;
  color: rgba(140, 146, 158, 0.5) !important;
  color: color-mix(in srgb, var(--text) 26%, transparent) !important;
  background: transparent !important;
  border-color: transparent !important;
  box-shadow: none !important;
  transform: none !important;
  cursor: default;
}
/* parts of the ribbon that don't apply while an entry is locked or in reading view */
.ribbon-group[inert] { opacity: 0.4; filter: grayscale(1); }


/* collapsed ribbon opened by clicking a tab: floats over the page until you click away */
.word-ribbon.peek { position: relative; z-index: 40; }
.word-ribbon.peek .word-ribbon-body {
  position: absolute; top: 100%; left: 0; right: 0;
  background: var(--panel); border-bottom: 1px solid var(--border);
  box-shadow: 0 10px 20px rgba(0, 0, 0, 0.22);
}

/* phone: the entry title lives in the top bar, like Samsung Notes */
.device.is-mobile .app.app .m-word-title {
  flex: 1 1 auto; width: 0; min-width: 0; height: 40px; padding: 0 8px;
  border: none; background: none; outline: none; color: var(--text);
  font-size: 19px; font-weight: 600; text-overflow: ellipsis;
}
.device.is-mobile .app.cloud .m-word-title { font-size: 24px; font-weight: 700; color: #1f3752; }
.device.is-mobile .app.diary .m-word-title { font-family: var(--font-hand); font-size: 26px; }
.device.is-mobile .m-word-title::placeholder { color: var(--text-muted); opacity: 0.8; }
.m-word-lock { flex: none; color: var(--text-muted); }
/* hidden on screen only, so printing still includes the title */
@media screen {
  .device.is-mobile .app.app .canvas-page .canvas-title,
  .device.is-mobile .app.app .canvas-page .canvas-rule { display: none; }
}

/* ============ LOADING SCREEN (bunny) ============ */
.splash { position: fixed; inset: 0; z-index: 9999; overflow: hidden; background: #fffaf3; color: #27415e; font-family: 'Nunito', sans-serif; transition: opacity 0.35s ease; }
.splash.fade { opacity: 0; pointer-events: none; }
.splash-logo { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; gap: 12px; font-size: 30px; font-weight: 800; transition: opacity 0.3s ease; }
.splash:not(.logo) .splash-logo { opacity: 0; }
.splash-text { position: absolute; top: 14%; left: 0; right: 0; margin: 0; text-align: center; font-family: 'Caveat', 'Nunito', cursive; font-size: 44px; font-weight: 700; opacity: 0; transition: opacity 0.4s ease; z-index: 1; }
.splash.breathe .splash-text, .splash.full .splash-text, .splash.fade .splash-text { opacity: 1; }
.splash-bunny { position: absolute; left: 0; right: 0; top: calc(100% + 140px); height: 160%; transition: top 1s cubic-bezier(0.4, 0, 0.2, 1); }
.splash.breathe .splash-bunny { top: 60%; }
.splash.full .splash-bunny, .splash.fade .splash-bunny { top: -30%; transition-duration: 0.55s; }
.splash-dome { position: absolute; top: 0; bottom: 0; left: -30%; right: -30%; background: #8fbfe3; border-radius: 50% 50% 0 0 / 170px 170px 0 0; }
.splash-ears { position: absolute; bottom: calc(100% - 22px); left: 50%; width: 220px; transform: translateX(-50%); }
.splash-face { position: absolute; top: 52px; left: 50%; width: 200px; transform: translateX(-50%); transition: top 0.55s cubic-bezier(0.4, 0, 0.2, 1); }
.splash.full .splash-face, .splash.fade .splash-face { top: 43.75%; }
@media (prefers-reduced-motion: reduce) { .splash-bunny, .splash-face { transition: none; } }
@media print { .splash { display: none; } }
/* date section headers (Today, Yesterday, Last month...) - a small pill so they stay readable on every theme and over the bunny picture */
.date-group-header {
  grid-column: 1 / -1; justify-self: start;
  margin: 12px 2px -6px; padding: 4px 13px; border-radius: 999px;
  font-size: 13px; font-weight: 700; letter-spacing: 0.01em; line-height: 1.4;
  color: var(--vb-text, var(--text)); background: var(--vb-bg, var(--panel));
  border: 1px solid var(--vb-border, var(--border));
  box-shadow: 0 2px 8px -3px rgba(0, 0, 0, 0.35);
}
.card-grid > .date-group-header:first-child { margin-top: 2px; }
.note-card { -webkit-touch-callout: none; -webkit-user-select: none; user-select: none; }

/* ============ RIBBON REDESIGN: fewer tabs, clear groups, readable states ============ */
/* top bar: where am I, is it saved, quick undo / redo */
.word-topbar-left { gap: 8px; }
.qat { display: flex; align-items: center; gap: 2px; }
.word-topbar-title { display: flex; align-items: center; justify-content: center; gap: 12px; min-width: 0; }
.word-topbar-name { font-weight: 600; max-width: 36vw; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.word-topbar-status { display: inline-flex; align-items: center; gap: 5px; font-size: 11.5px; color: var(--text-muted); white-space: nowrap; }
.word-topbar-status.saved svg { color: var(--success, #3f8a5a); }
.word-share-btn { display: inline-flex; align-items: center; gap: 6px; }

/* tabs */
.word-ribbon-tab { transition: background-color 0.12s ease, color 0.12s ease; }
.word-ribbon-tab:focus-visible, .ribbon-btn:focus-visible, .seg-btn:focus-visible, .style-swatch:focus-visible, .ribbon-pop-item:focus-visible, .color-chip:focus-visible {
  outline: 2px solid var(--accent); outline-offset: 1px;
}

/* groups wrap onto a second row on narrow windows instead of hiding behind a scroll bar */
.device.is-desktop .word-ribbon-body { flex-wrap: wrap; row-gap: 8px; overflow-x: visible; min-height: 0; }
.ribbon-group { padding: 0 14px; }
.ribbon-group-content { min-height: 58px; }
.ribbon-group-stacked { justify-content: center; align-items: flex-start; }

/* big labelled buttons for the actions people look for first */
.ribbon-tile {
  flex-direction: column; justify-content: center; gap: 5px;
  height: 58px; min-width: 62px; padding: 6px 10px;
  font-size: 11.5px; line-height: 1.1; white-space: nowrap; border-radius: 8px;
}
.ribbon-tile svg { flex-shrink: 0; }
.ribbon-tile-glyph { height: 22px; line-height: 22px; font-size: 20px; font-family: 'Times New Roman', serif; }
.ribbon-tile-number { height: 22px; line-height: 22px; font-size: 16px; font-weight: 600; }
.ribbon-clipboard .ribbon-tile { height: 100%; min-height: 58px; }
.ribbon-btn { border-radius: 6px; }
.ribbon-sep { width: 1px; height: 18px; margin: 0 4px; background: var(--border-strong); flex-shrink: 0; }
.ribbon-select-font { width: 150px; }

/* a labelled setting inside a group */
.ribbon-field { display: flex; align-items: center; justify-content: space-between; gap: 12px; width: 100%; font-size: 12px; color: var(--text-muted); }
.ribbon-field > span:first-child { display: inline-flex; align-items: center; gap: 5px; min-width: 78px; }
.ribbon-field .ribbon-swatches { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }

/* segmented choice: one of a few, the chosen one is filled */
.seg { display: inline-flex; border: 1px solid var(--border-strong); border-radius: 8px; overflow: hidden; }
.seg-btn {
  height: 26px; padding: 0 11px; border: none; border-right: 1px solid var(--border);
  background: transparent; color: var(--text); font-size: 12px; cursor: pointer;
  display: inline-flex; align-items: center; gap: 5px; transition: background-color 0.12s ease, color 0.12s ease;
}
.seg-btn:last-child { border-right: none; }
.seg-btn:hover { background: var(--hover); }
.seg-btn.on { background: var(--accent); color: #fff; }

/* colour buttons: click applies the last colour, the arrow picks another */
.ribbon-split { display: inline-flex; align-items: center; }
.ribbon-split-main { padding: 0 6px; border-top-right-radius: 0; border-bottom-right-radius: 0; }
.ribbon-split-caret { min-width: 16px; width: 16px; padding: 0; border-top-left-radius: 0; border-bottom-left-radius: 0; }
.ribbon-color-icon { display: inline-flex; flex-direction: column; align-items: center; gap: 1px; }
.ribbon-swatch { display: block; width: 15px; height: 3px; border-radius: 2px; box-shadow: 0 0 0 1px rgba(0, 0, 0, 0.14); }
.ribbon-btn.open { background: var(--accent-soft-strong); border-color: color-mix(in srgb, var(--accent) 40%, transparent); }

/* pop-up menus */
.ribbon-pop {
  position: fixed; z-index: 2000; min-width: 200px; max-width: calc(100vw - 16px);
  display: flex; flex-direction: column; gap: 2px; padding: 6px;
  background: var(--menu-bg, var(--panel)); color: var(--text);
  border: 1px solid var(--border-strong); border-radius: 12px;
  box-shadow: 0 16px 40px -12px rgba(0, 0, 0, 0.45);
}
.ribbon-pop-title { padding: 4px 8px 2px; font-size: 11px; font-weight: 600; letter-spacing: 0.04em; text-transform: uppercase; color: var(--text-muted); }
.ribbon-pop-item {
  display: flex; align-items: center; gap: 10px; width: 100%; min-height: 34px; padding: 0 10px;
  border: none; border-radius: 8px; background: transparent; color: var(--text);
  font: inherit; font-size: 13px; text-align: left; cursor: pointer;
}
.ribbon-pop-item:hover:not(:disabled) { background: var(--hover); }
.ribbon-pop-item.on { background: var(--accent-soft-strong); color: var(--accent); }
.ribbon-pop-item:disabled { opacity: 0.4; cursor: default; }
.ribbon-pop-palette { display: grid; grid-template-columns: repeat(5, 1fr); gap: 8px; padding: 6px 8px 8px; }
.ribbon-pop-palette.symbols { grid-template-columns: repeat(6, 1fr); gap: 4px; }
.color-chip { width: 28px; height: 28px; padding: 0; justify-self: center; border: none; border-radius: 50%; box-shadow: 0 0 0 1px rgba(0, 0, 0, 0.18); cursor: pointer; transition: transform 0.1s ease; }
.color-chip:hover { transform: scale(1.1); }
.color-chip.on { box-shadow: 0 0 0 2px var(--menu-bg, var(--panel)), 0 0 0 4px var(--accent); }
.ribbon-pop-custom { position: relative; justify-content: space-between; }
.ribbon-pop-custom input[type="color"] { width: 32px; height: 24px; padding: 0; border: none; background: none; cursor: pointer; }

/* shown instead of silently dead buttons while an entry is locked or in reading view */
.ribbon-notice {
  display: flex; align-items: center; gap: 10px; align-self: center;
  padding: 8px 12px; border-radius: 10px; font-size: 12.5px;
  background: var(--danger-soft, rgba(220, 38, 38, 0.1)); color: var(--text);
}
.device.is-desktop .ribbon-notice { flex: 1 0 100%; }
.ribbon-notice svg { color: var(--danger, #dc2626); flex-shrink: 0; }
.ribbon-notice-btn { height: 28px; margin-left: auto; padding: 0 12px; border: none; border-radius: 8px; background: var(--accent); color: #fff; font-weight: 600; font-size: 12px; cursor: pointer; }

/* the chosen style lights up */
.style-swatch.on { border-color: var(--accent); background: var(--accent-soft-strong); box-shadow: inset 0 -2px 0 var(--accent); }

/* phone: bigger touch targets */
.device.is-mobile .ribbon-tile { height: 64px; min-width: 66px; }
.device.is-mobile .seg-btn { height: 36px; }
.device.is-mobile .ribbon-pop-item { min-height: 42px; }
.device.is-mobile .color-chip { width: 34px; height: 34px; }


/* ============ PHONE EDITOR: formatting sheet, quieter top bar, sectioned menu ============ */
.device.is-mobile .m-sheet {
  order: 4; flex: none; display: flex; flex-direction: column; position: relative; z-index: 20;
  max-height: min(50dvh, 400px); background: var(--panel); color: var(--text);
  border-top: 1px solid var(--border-strong); border-radius: 22px 22px 0 0;
  box-shadow: 0 -14px 32px -14px rgba(0, 0, 0, 0.38);
  animation: m-sheet-up 0.22s cubic-bezier(0.2, 0, 0, 1);
}
@keyframes m-sheet-up { from { transform: translateY(24px); opacity: 0; } to { transform: none; opacity: 1; } }
@media (prefers-reduced-motion: reduce) { .device.is-mobile .m-sheet { animation: none; } }
.m-sheet-head { flex: none; display: flex; align-items: center; gap: 6px; padding: 10px 8px 6px 12px; }
.m-sheet-tabs { flex: 1; min-width: 0; display: grid; grid-template-columns: repeat(4, 1fr); gap: 4px; padding: 4px; background: var(--field); border-radius: 16px; }
.m-sheet-tabs button {
  height: 46px; border: none; border-radius: 12px; background: transparent; color: var(--text-muted);
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 2px;
  font: inherit; font-size: 11.5px; font-weight: 650; cursor: pointer;
}
.m-sheet-tabs button.on { background: var(--accent-soft-strong); color: var(--purple-light); }
.m-sheet-tabs button:active { background: var(--pressed); }
.m-sheet-close { flex: none; width: 44px; height: 44px; border: none; border-radius: 14px; background: transparent; color: var(--text-muted); display: flex; align-items: center; justify-content: center; cursor: pointer; }
.m-sheet-close:active { background: var(--pressed); }
.m-sheet-body { flex: 1; min-height: 0; overflow-y: auto; overscroll-behavior: contain; -webkit-overflow-scrolling: touch; padding: 6px 14px 14px; display: flex; flex-direction: column; gap: 16px; }
.m-sec { display: flex; flex-direction: column; gap: 8px; }
.m-label { font-size: 11.5px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; color: var(--text-muted); padding-left: 2px; }
.m-row { display: flex; gap: 8px; }
.m-select { height: 48px; border: 1px solid var(--border-strong); border-radius: 14px; background: var(--field); color: var(--text); font: inherit; font-size: 15px; padding: 0 12px; }
.m-select-font { flex: 1; min-width: 0; }
.m-select-size { flex: 0 0 96px; }
.m-toggles { display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; }
.m-grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
.m-grid-4 { display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; }
.m-tog, .m-btn, .m-tile, .m-style {
  border: 1px solid var(--border); background: var(--field); color: var(--text); font: inherit; cursor: pointer;
  border-radius: 14px; display: flex; align-items: center; justify-content: center;
}
.m-tog { height: 50px; }
.m-btn { height: 48px; gap: 8px; font-size: 14px; font-weight: 600; padding: 0 10px; }
.m-tile { min-height: 68px; flex-direction: column; gap: 5px; font-size: 12px; font-weight: 600; padding: 8px 4px; text-align: center; line-height: 1.15; }
.m-tile svg, .m-tile-glyph { color: var(--purple-light); }
.m-tile-glyph { font-size: 20px; line-height: 21px; font-weight: 600; }
.m-tog:active, .m-btn:active, .m-tile:active, .m-style:active { background: var(--pressed); }
.m-tog.on, .m-btn.on, .m-tile.on, .m-style.on { background: var(--accent-soft-strong); border-color: color-mix(in srgb, var(--accent) 50%, transparent); color: var(--purple-light); }
.m-tog:disabled, .m-btn:disabled, .m-tile:disabled { opacity: 0.4; }
.m-btn.danger { color: var(--danger, #dc2626); }
.m-style { flex-direction: column; align-items: flex-start; justify-content: center; gap: 2px; min-height: 64px; padding: 8px 14px; }
.m-style-preview { font-size: 18px; line-height: 1.1; }
.m-style[data-style="h1"] .m-style-preview { font-size: 24px; font-weight: 800; }
.m-style[data-style="h2"] .m-style-preview { font-size: 20px; font-weight: 750; }
.m-style[data-style="h3"] .m-style-preview { font-size: 17px; font-weight: 700; }
.m-style-label { font-size: 12px; font-weight: 550; color: var(--text-muted); }
.m-swatches { display: flex; flex-wrap: wrap; gap: 10px; }
.m-sw {
  position: relative; width: 38px; height: 38px; border-radius: 50%; border: none; padding: 0; cursor: pointer;
  box-shadow: 0 0 0 1px var(--border-strong); display: flex; align-items: center; justify-content: center; color: var(--text);
}
.m-sw.on { box-shadow: 0 0 0 2px var(--panel), 0 0 0 4px var(--accent); }
.m-sw-custom { background: conic-gradient(#f43f5e, #f59e0b, #84cc16, #06b6d4, #6366f1, #d946ef, #f43f5e); color: #fff; }
.m-sw-custom input { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; cursor: pointer; }
.m-sw-none { background: var(--field); }
.m-seg { display: flex; padding: 3px; background: var(--field); border: 1px solid var(--border); border-radius: 14px; }
.m-seg button { flex: 1; height: 42px; border: none; border-radius: 11px; background: transparent; color: var(--text); font: inherit; font-size: 14px; font-weight: 600; cursor: pointer; display: flex; align-items: center; justify-content: center; gap: 6px; }
.m-seg button.on { background: var(--accent-soft-strong); color: var(--purple-light); }
.m-symbols { padding-top: 4px; }
.m-symbol { width: 42px; height: 42px; border-radius: 12px; border: 1px solid var(--border); background: var(--field); color: var(--text); font-size: 18px; cursor: pointer; }
.m-more { border: 1px dashed var(--border-strong); border-radius: 14px; padding: 0 10px 10px; }
.m-more summary { list-style: none; min-height: 46px; display: flex; align-items: center; font-size: 13.5px; font-weight: 600; color: var(--text-muted); cursor: pointer; }
.m-more summary::-webkit-details-marker { display: none; }
.m-more[open] summary { color: var(--text); }

/* top bar: Done | title | Find | More */
.device.is-mobile .m-word-btn[aria-label="Find in entry"] { color: var(--text); }

/* more menu: sections instead of one long list */
.m-word-menu .m-menu-sec { padding: 12px 16px 4px; font-size: 11px; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase; color: var(--text-muted); }
.m-word-menu .m-menu-sec:first-child { padding-top: 6px; }
.m-word-menu .m-menu-state { margin-left: auto; font-size: 12.5px; font-weight: 500; color: var(--text-muted); }
.m-word-menu [aria-checked="true"] .m-menu-state { color: var(--purple-light); font-weight: 700; }

/* bottom bar: a handful of essentials and one obvious way into the rest */
.device.is-mobile .m-format .m-format-pill {
  flex: 0 0 auto; height: 42px; margin: 3px 10px 3px 4px; padding: 0 12px 0 14px; flex-direction: row; gap: 4px;
  border: none; border-left: none; border-radius: 21px; background: var(--accent-soft-strong); color: var(--purple-light);
}
.device.is-mobile .m-format .m-format-pill.on { background: var(--accent); color: #fff; }
.m-format-aa { font-size: 17px; font-weight: 700; letter-spacing: -0.01em; font-family: Georgia, 'Times New Roman', serif; }

.device.is-mobile .m-format-history button { flex: 0 0 42px; width: 42px; }
.device.is-mobile .m-format-scroll > button, .device.is-mobile .m-format-scroll > .m-format-color { flex: 1 0 40px; min-width: 40px; }
.device.is-mobile .m-format .m-format-pill { margin: 3px 8px 3px 2px; padding: 0 10px 0 12px; }
/* phone home: simple header (title + settings), search, one row of chips */
.m-home-title { flex: 1; min-width: 0; margin: 0; font-size: 28px; font-weight: 800; letter-spacing: -0.03em; line-height: 44px; color: var(--text); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.device.is-mobile .m-home-back { margin-left: -4px; }
.device.is-mobile .m-home-back + .m-home-title { margin-left: -2px; }
.m-search input[type="search"]::-webkit-search-cancel-button { -webkit-appearance: none; appearance: none; display: none; }
.search-clear { display: flex; align-items: center; justify-content: center; flex: none; width: 32px; height: 32px; margin-right: -6px; border: none; border-radius: 50%; background: transparent; color: var(--text-muted); cursor: pointer; }
.app.diary .search-clear, .app.cloud .search-clear { color: #6b4a42; }
mark.search-hit { background: rgba(250, 204, 21, 0.55); color: inherit; border-radius: 3px; padding: 0 1px; }
.m-card-hit { display: none; }
.device.is-mobile .m-card-hit { display: block; margin-top: 3px; font-size: 13px; line-height: 1.35; color: var(--text-muted); overflow: hidden; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; }

/* phone: find bar = search box on top (full width), options underneath */
.find-break { display: none; }
.device.is-mobile .find-panel .find-row:first-child { flex-wrap: wrap; row-gap: 2px; }
.device.is-mobile .find-row > svg:first-child { order: 0; flex: none; }
.device.is-mobile .find-row input { order: 1; flex: 1 1 0; min-width: 0; }
.device.is-mobile .find-close { order: 2; }
.device.is-mobile .find-break { display: block; order: 3; flex: 0 0 100%; height: 0; }
.device.is-mobile .find-count { order: 4; margin-right: auto; min-width: 0; padding-left: 4px; text-align: left; }
.device.is-mobile .find-step, .device.is-mobile .find-toggle { order: 5; }

/* phone: date headers hug their text instead of stretching across the list */
.device.is-mobile .date-group-header { align-self: flex-start; width: fit-content; max-width: 100%; }

/* phone: selecting entries - compact bar, search and chips tucked away */
.device.is-mobile .selecting .m-search-row, .device.is-mobile .selecting .m-chips { display: none; }
.device.is-mobile .selection-topbar { flex-direction: column; align-items: stretch; flex-wrap: nowrap; gap: 2px; padding: 6px 8px 8px; }
.device.is-mobile .selection-cancel { align-self: flex-start; height: 40px; font-size: 15px; }
.device.is-mobile .selection-topbar-actions { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 2px; width: 100%; margin: 0; }
.device.is-mobile .selection-action-wrap { display: block; }
.device.is-mobile .selection-action-wrap > .selection-action { width: 100%; }
.device.is-mobile .selection-action { flex-direction: column; justify-content: center; gap: 3px; height: auto; min-height: 58px; padding: 6px 2px; font-size: 12px; line-height: 1.15; text-align: center; white-space: normal; }
.device.is-mobile .selection-action-icon svg { width: 20px; height: 20px; }
.device.is-mobile .selection-move-menu { top: calc(100% + 4px); left: 0; }

/* phone header: crisp text - no frosted blur behind the tabs, no glow on the text */
.device.is-mobile .app.cloud .m-tabs { background: rgba(255, 250, 244, 0.94); -webkit-backdrop-filter: none; backdrop-filter: none; }
.device.is-mobile .app.cloud .m-tab { color: #3d5878; text-shadow: none; -webkit-font-smoothing: antialiased; }
.device.is-mobile .app.cloud .m-tab.on { color: var(--accent); }
.device.is-mobile .app.diary .m-tab { text-shadow: none; }
.device.is-mobile .m-top, .device.is-mobile .m-tabs, .device.is-mobile .m-tab { filter: none; }

/* find bar: clear, readable search box on every theme */
.find-panel .find-row input { background: var(--field, #fffaf4); color: var(--text); border: 1px solid var(--border-strong, rgba(0, 0, 0, 0.25)); border-radius: 10px; box-shadow: none; outline: none; -webkit-appearance: none; appearance: none; }
.find-panel .find-row input::placeholder { color: var(--text-muted); opacity: 1; }
.find-panel .find-row input:focus { border-color: var(--accent); box-shadow: 0 0 0 3px var(--ring, rgba(90, 130, 190, 0.3)); background: var(--field, #fffaf4); color: var(--text); }
.app.cloud .find-panel { background: rgba(255, 250, 244, 0.96); -webkit-backdrop-filter: none; backdrop-filter: none; }
.app.cloud .find-panel .find-row input { background: #fffdf9; color: #27415e; }
.device.is-mobile .find-panel { gap: 2px; padding: 8px 12px 6px; }

/* ---- selecting entries: a clear bar on top, and folder choices in a sheet instead of a cramped popover ---- */
.device .app .selection-topbar { position: sticky; top: calc(env(safe-area-inset-top, 0px) + 6px); z-index: 20; flex-direction: column; align-items: stretch; flex-wrap: nowrap; gap: 4px; padding: 8px 10px 10px; border-radius: 20px; box-shadow: var(--shadow-md, 0 8px 24px -12px rgba(15, 23, 42, 0.35)); }
.device .app .selection-head { display: flex; align-items: center; gap: 6px; min-height: 44px; }
.device .app .selection-cancel { align-self: auto; display: inline-flex; align-items: center; justify-content: center; width: 40px; min-width: 40px; height: 40px; min-height: 40px; padding: 0; border-radius: 50%; flex: none; }
.device .app .selection-count { flex: 1; min-width: 0; font-size: 16px; font-weight: 700; letter-spacing: -0.01em; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.device .app .selection-all { display: inline-flex; align-items: center; gap: 6px; flex: none; height: 36px; padding: 0 14px; border: 1px solid var(--border-strong, var(--border)); border-radius: 999px; background: transparent; color: var(--text); font: inherit; font-size: 13px; font-weight: 600; cursor: pointer; }
.device .app .selection-all:hover:not(:disabled) { background: var(--accent-soft, rgba(99, 102, 241, 0.12)); }
.device .app .selection-all.on { background: var(--accent-soft, rgba(99, 102, 241, 0.12)); border-color: var(--accent); color: var(--accent); }
.device .app .selection-all:disabled { opacity: 0.4; cursor: default; }
.device .app .selection-topbar-actions { display: grid; grid-template-columns: repeat(auto-fit, minmax(62px, 1fr)); gap: 4px; width: 100%; margin: 0; padding-top: 6px; border-top: 1px solid var(--border); }
.device .app .selection-action { flex-direction: column; justify-content: center; align-items: center; gap: 4px; width: 100%; min-height: 56px; padding: 6px 2px; border-radius: 14px; font-size: 12px; font-weight: 600; line-height: 1.15; text-align: center; white-space: normal; }
.device .app .selection-action-icon svg { width: 21px; height: 21px; }
.device .app .selection-action.danger { color: #d64545; }
.device .app .selection-action.danger:hover:not(:disabled) { background: rgba(239, 68, 68, 0.12); color: #c22; }
.device .app .selection-action:disabled { opacity: 0.4; }

.sheet-scrim { position: fixed; inset: 0; z-index: 900; display: flex; align-items: flex-end; justify-content: center; background: rgba(10, 14, 28, 0.42); animation: sheet-fade 0.16s ease-out; }
.sheet { display: flex; flex-direction: column; width: 100%; max-width: 520px; max-height: min(72vh, 560px); padding: 8px 12px calc(14px + env(safe-area-inset-bottom, 0px)); border-radius: 24px 24px 0 0; background: var(--menu-bg, var(--panel)); color: var(--text); box-shadow: 0 -12px 40px -16px rgba(10, 14, 28, 0.5); animation: sheet-up 0.22s cubic-bezier(0.2, 0.9, 0.3, 1); }
.sheet-grab { flex: none; width: 40px; height: 4px; margin: 2px auto 10px; border-radius: 2px; background: var(--border-strong, var(--border)); }
.sheet-title { flex: none; margin: 0 6px 8px; font-size: 16px; font-weight: 700; letter-spacing: -0.01em; }
.sheet-list { display: flex; flex-direction: column; gap: 2px; overflow-y: auto; overscroll-behavior: contain; -webkit-overflow-scrolling: touch; }
.sheet-row { display: flex; align-items: center; gap: 12px; width: 100%; min-height: 52px; padding: 6px 10px; border: 0; border-radius: 14px; background: transparent; color: var(--text); font: inherit; font-size: 15px; font-weight: 550; text-align: left; cursor: pointer; }
.sheet-row:hover:not(:disabled), .sheet-row:active:not(:disabled) { background: var(--hover, rgba(127, 127, 127, 0.12)); }
.sheet-row:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; }
.sheet-row-icon { display: inline-flex; align-items: center; justify-content: center; flex: none; width: 36px; height: 36px; border-radius: 50%; background: color-mix(in srgb, var(--pill, var(--accent)) 18%, transparent); color: color-mix(in srgb, var(--pill, var(--accent)) 60%, var(--text)); }
.sheet-row-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.sheet-row-count { flex: none; min-width: 24px; padding: 2px 8px; border-radius: 999px; background: var(--hover, rgba(127, 127, 127, 0.12)); font-size: 12px; font-weight: 600; color: var(--text-muted); text-align: center; }
.sheet-row-tag { display: inline-flex; align-items: center; gap: 4px; flex: none; font-size: 12px; font-weight: 600; color: var(--text-muted); }
.sheet-row.here { opacity: 0.7; cursor: default; }
.sheet-row.new { margin-top: 4px; border: 1px dashed var(--border-strong, var(--border)); }
.sheet-row.new .sheet-row-icon, .sheet-row.plain .sheet-row-icon { background: var(--hover, rgba(127, 127, 127, 0.12)); color: var(--text); }
@keyframes sheet-up { from { transform: translateY(24px); opacity: 0; } to { transform: none; opacity: 1; } }
@keyframes sheet-fade { from { opacity: 0; } to { opacity: 1; } }
@media (min-width: 700px) { .sheet-scrim { align-items: center; } .sheet { border-radius: 22px; max-width: 400px; padding-bottom: 14px; } }
@media (prefers-reduced-motion: reduce) { .sheet, .sheet-scrim { animation: none; } }
/* ============ AUTO-PAGINATION: pages are fixed Letter-sized sheets ============ */
/* block, not flex: a flex item with an aspect-ratio can't grow past its ratio, and we need to see the overflow */
.canvas.paginated .canvas-page-wrap { display: block; }
.canvas.paginated .canvas-page-wrap .page-meta { margin-bottom: 6px; }
.canvas.paginated .canvas-page { aspect-ratio: 8.5 / 11; }
.canvas.paginated .canvas-page-wrap.orientation-landscape .canvas-page { aspect-ratio: 11 / 8.5; }
.canvas.paginated .canvas-input { min-height: 1.8em; }
.canvas.paginated .canvas-input > :last-child { margin-bottom: 0; } /* so a full page isn't pushed taller by the last paragraph's gap */
/* ============ PHONE: separate pages, like Samsung Notes ============ */
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas { padding: 10px 10px 24px; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-stack { gap: 14px; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page-wrap { flex: none; width: 100%; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-stack .canvas-page-wrap .canvas-page {
  display: block; flex: none; position: relative; border-radius: 14px;
  padding: 16px 16px 30px; box-shadow: 0 2px 12px rgba(0, 0, 0, 0.3); border: 1px solid var(--border-strong, rgba(255, 255, 255, 0.14));
}
.device.is-mobile .app.dark:not(.pages-view):not(.word-layout) .canvas { background: #070b16; }
.device.is-mobile .app.dark:not(.pages-view):not(.word-layout) .canvas-stack .canvas-page-wrap .canvas-page { background: #131a2e; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-stack .canvas-page-wrap .canvas-page .canvas-input { flex: none; min-height: 1.8em; }
.device.is-mobile .app.app:not(.pages-view):not(.word-layout) .canvas-page::after {
  content: attr(data-page); display: block; position: absolute; right: 14px; bottom: 8px;
  font-size: 11px; font-weight: 600; letter-spacing: 0.03em; color: var(--text-muted); opacity: 0.8; pointer-events: none;
}
/* ============ PHONE: Page layout, like Word's Print Layout ============
   Real A4 sheets (794 x 1123 px, Word's 1-inch margins) on a grey desk, shrunk to fit the
   screen width with a thin shadow; pinch or the Zoom buttons enlarge them, and the page then scrolls sideways. */
.device.is-mobile .app.app.word-layout .canvas.word-layout {
  --wl-desk: #e3e3e3;
  --wl-desk: color-mix(in srgb, var(--paper) 88%, #000); /* a shade darker than the page, like Word's grey desk */
  display: block; padding: 8px 0 28px; background: var(--wl-desk); overflow: auto; touch-action: pan-x pan-y;
}
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack {
  width: max-content; margin: 0 auto; padding: 0 8px; gap: 16px; align-items: center; transform: none;
}
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack .canvas-page-wrap {
  width: 794px; max-width: none; flex: none; gap: 0;
}
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack .canvas-page-wrap.orientation-landscape { width: 1123px; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .page-meta { display: none; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack .canvas-page-wrap .canvas-page {
  display: block; flex: none; width: 794px; max-width: none; min-height: 0; aspect-ratio: 210 / 297; box-sizing: border-box;
  padding: 96px; border: none; border-radius: 0; background: var(--paper); color: var(--paper-text);
  box-shadow: 0 0 0 1px rgba(0, 0, 0, 0.06), 0 1px 4px rgba(0, 0, 0, 0.22);
}
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack .canvas-page-wrap.orientation-landscape .canvas-page { width: 1123px; aspect-ratio: 297 / 210; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack .canvas-page-wrap .canvas-page.margins-narrow { padding: 48px; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-stack .canvas-page-wrap .canvas-page.margins-wide { padding: 96px 192px; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-page::after { content: none; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-rule { display: none; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-title { font-size: 32px; line-height: 1.25; margin-bottom: 26px; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .canvas-input { font-size: 19px; min-height: 0; flex: none; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .new-page-row { display: flex; justify-content: center; max-width: none; margin: 8px 0 0; }
.device.is-mobile .app.app.word-layout .canvas.word-layout .new-page-btn {
  width: 44px; height: 44px; padding: 0; justify-content: center; border-radius: 50%; font-size: 0; gap: 0;
  border: none; background: var(--paper); color: var(--paper-text); box-shadow: 0 1px 4px rgba(0, 0, 0, 0.22);
}
.device.is-mobile .app.app.word-layout .canvas.word-layout .new-page-btn svg { width: 22px; height: 22px; }
.app.cloud .canvas.word-layout { background: transparent; }

/* phone normal view: pinch-zoomed pages scroll sideways as well as up and down */
.device.is-mobile .app.app .canvas.pages-view { display: block; overflow: auto; }
.device.is-mobile .app.app .canvas.pages-view .canvas-stack { flex: none; margin: 0; }
/* cloud theme: the wallpaper shows around the pages in the phone editor, like before */
.device.is-mobile .app.cloud.app .canvas.pages-view,
.device.is-mobile .app.cloud.app.word-layout .canvas.word-layout { background: transparent; }
.device.is-mobile .app.cloud.app .canvas.pages-view { padding: 6px 6px 20px; }
.device.is-mobile .app.cloud.app .canvas.pages-view .canvas-stack { gap: 12px; }
.device.is-mobile .app.cloud.app .canvas.pages-view .canvas-page.canvas-page,
.device.is-mobile .app.cloud.app .canvas.pages-view .canvas-page.canvas-page.is-current {
  border: 1px solid rgba(255, 255, 255, 0.9); border-radius: 18px;
  box-shadow: 0 22px 50px -14px rgba(20, 46, 80, 0.55), 0 3px 8px rgba(20, 46, 80, 0.1);
}
.device.is-mobile .app.cloud.app .canvas.pages-view .new-page-btn,
.device.is-mobile .app.cloud.app.word-layout .canvas.word-layout .new-page-btn { background: rgba(255, 250, 244, 0.92); box-shadow: 0 6px 16px -6px rgba(20, 46, 80, 0.55); }
.device.is-mobile .app.app .canvas.pages-view .sn-page-hud,
.device.is-mobile .app.app .canvas.word-layout .sn-page-hud { width: 100%; }
/* Recently deleted (phone): a header that says how it works, a labelled Restore button, swipe right to restore */
.device.is-mobile .m-rd-head { display: flex; flex-direction: column; gap: 6px; padding: 0 2px; margin-bottom: 12px; order: 1; flex: none; }
.device.is-mobile .m-rd-top { display: flex; align-items: center; gap: 6px; }
.device.is-mobile .m-rd-back {
  display: flex; align-items: center; justify-content: center; width: 40px; height: 40px; margin-left: -8px;
  border-radius: 50%; border: none; background: transparent; color: var(--text);
}
.device.is-mobile .m-rd-back:active { background: var(--pressed); }
.device.is-mobile .m-rd-title { flex: 1; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.02em; color: var(--text); }
.device.is-mobile .m-rd-note { margin: 0; font-size: 13.5px; line-height: 1.4; color: var(--text-muted); }
.device.is-mobile .note-card .note-card-restore {
  width: auto; height: 36px; padding: 0 12px 0 10px; margin: 0; gap: 6px; display: inline-flex; align-items: center;
  border-radius: 18px; border-color: transparent; background: var(--accent); color: #fff; font-size: 13.5px; font-weight: 600;
}
.device.is-mobile .note-card .note-card-restore svg { width: 15px; height: 15px; }
.device.is-mobile .note-card .m-restore-label { display: inline; }
.device.is-mobile .note-card .note-card-delete { width: 36px; height: 36px; margin: 0 -4px 0 6px; }
.device.is-mobile .swipe-fav.swipe-restore { background: #16a34a; }
.device.is-mobile .swipe-wrap[data-armed] .swipe-fav.swipe-restore { background: #15803d; }
/* settings menu: pick any theme in one tap */
.m-theme-label { padding: 8px 14px 4px; font-size: 11px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; color: var(--text-muted); }
.kebab-dropdown .m-theme-row { display: grid; grid-template-columns: repeat(5, 1fr); gap: 4px; padding: 2px 8px 8px; }
.kebab-dropdown .m-theme-row .m-theme-opt {
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px;
  width: auto; min-height: 52px; padding: 6px 2px; border-radius: 12px; font-size: 10.5px; font-weight: 600;
  border: 1.5px solid transparent; color: var(--text-muted); background: transparent;
}
.kebab-dropdown .m-theme-row .m-theme-opt.on { border-color: var(--purple); color: var(--text); background: var(--ring); }
/* editor menu: the same one-tap theme picker */
.m-word-menu .m-menu-theme { display: grid; grid-template-columns: repeat(5, 1fr); gap: 4px; padding: 2px 6px 6px; }
.m-word-menu .m-menu-theme .m-theme-opt {
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px;
  min-width: 0; min-height: 52px; padding: 6px 2px; border-radius: 12px; font-size: 10.5px; font-weight: 600;
  border: 1.5px solid transparent; color: var(--text-muted); background: transparent; text-align: center;
}
.m-word-menu .m-menu-theme .m-theme-opt.on { border-color: var(--purple); color: var(--text); background: var(--ring); }
/* folder colour picker */
.fc-grid { display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; padding: 6px 6px 12px; justify-items: center; }
.fc-swatch {
  width: 44px; height: 44px; padding: 0; border-radius: 50%; border: 3px solid var(--menu-bg, var(--panel));
  background: var(--sw); color: #fff; display: flex; align-items: center; justify-content: center; cursor: pointer;
}
.fc-swatch[aria-checked="true"] { box-shadow: 0 0 0 2.5px var(--sw); }
.fc-swatch:focus-visible { outline: 2px solid var(--text); outline-offset: 3px; }
.device.is-desktop .fc-scrim { align-items: center; }
.device.is-desktop .fc-sheet { max-width: 372px; border-radius: 20px; padding: 16px 12px 12px; }
.device.is-desktop .fc-sheet .sheet-grab { display: none; }
.mf-color { width: 54px; display: flex; align-items: center; justify-content: center; border: none; border-left: 1px solid var(--border); background: transparent; cursor: pointer; }
.mf-color:active { background: var(--pressed); }
.mf-color-dot { width: 22px; height: 22px; border-radius: 50%; background: var(--chip, var(--accent)); box-shadow: 0 0 0 2px var(--border); }
/* entry cards: a line of the entry's text under its title, like Samsung Notes */
.m-card-preview { display: none; }
.device.is-mobile .m-card-preview {
  display: block; grid-column: 1; grid-row: 2; min-width: 0; margin-top: 1px;
  font-size: 13.5px; line-height: 1.35; color: var(--text-muted); opacity: 0.9;
  overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
}
.device.is-mobile .note-card:has(.m-card-preview) .m-card-sub { grid-row: 3; font-size: 12.5px; opacity: 0.8; }
.device.is-mobile .note-card:has(.m-card-preview) .note-card-star,
.device.is-mobile .note-card:has(.m-card-preview) .select-check { grid-row: 1 / span 3; }
/* search results: the matching text sits under the title, not beside the star */
.device.is-mobile .note-card .m-card-hit { grid-column: 1; grid-row: 3; min-width: 0; }
.device.is-mobile .note-card:has(.m-card-hit) .note-card-star,
.device.is-mobile .note-card:has(.m-card-hit) .select-check { grid-row: 1 / span 3; }
/* Page look colour shows as a strip along the top of each page on phones */
.device.is-mobile .app .canvas-page.has-accent { position: relative; }
.device.is-mobile .app .canvas-page.has-accent::before { content: ''; display: block; position: absolute; left: 0; right: 0; top: 0; bottom: auto; width: auto; height: 5px; background: var(--page-accent); border-radius: inherit; border-bottom-left-radius: 0; border-bottom-right-radius: 0; pointer-events: none; z-index: 1; }
.device.is-mobile .app .canvas-page.has-accent[class*="page-border-"] { border-color: var(--page-accent) !important; }
/* comments are tappable */
.device.is-mobile .doc-comment { cursor: pointer; }
/* Reading view: a clear way back to editing */
.m-read-exit { display: none; }
.device.is-mobile .m-read-exit {
  display: inline-flex; align-items: center; gap: 8px; position: fixed; z-index: 40;
  right: 16px; bottom: calc(18px + env(safe-area-inset-bottom, 0px));
  padding: 12px 20px; border: none; border-radius: 999px; font: inherit; font-weight: 600; font-size: 15px;
  background: var(--accent); color: #fff; box-shadow: 0 6px 18px rgba(0,0,0,.28);
}
/* ---- theme picker sheet ---- */
.th-scrim { background: rgba(10, 14, 28, 0.15); }
.fc-head { display: flex; align-items: center; gap: 10px; margin: 2px 6px 10px; }
.fc-head .sheet-title { flex: 1; margin: 0; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.fc-done { flex: none; min-height: 40px; padding: 0 6px; border: none; background: none; color: var(--accent); font: inherit; font-weight: 650; font-size: 15px; cursor: pointer; }
.th-grid { display: grid; grid-template-columns: repeat(5, 1fr); gap: 8px; padding: 0 2px 6px; }
.th-card { display: flex; flex-direction: column; align-items: center; gap: 6px; padding: 0; border: none; background: none; color: var(--text-muted); font: inherit; cursor: pointer; }
.th-card.on { color: var(--text); }
.th-mini { display: flex; justify-content: center; align-items: flex-end; width: 100%; aspect-ratio: 3 / 4; border-radius: 12px; overflow: hidden; padding-top: 10px; box-shadow: 0 0 0 1px var(--border); transition: box-shadow 0.15s; }
.th-card.on .th-mini { box-shadow: 0 0 0 2.5px var(--accent); }
.th-mini-page { display: flex; flex-direction: column; gap: 5px; width: 64%; height: 100%; padding: 8px 6px; border-radius: 5px 5px 0 0; }
.th-mini-page > span { display: block; height: 4px; width: 100%; border-radius: 2px; }
.th-name { font-size: 12.5px; font-weight: 600; }
/* one "Theme" row in the menus */
.m-theme-entry { display: flex !important; align-items: center; gap: 12px; width: 100%; }
.m-theme-entry-now { margin-left: auto; display: inline-flex; align-items: center; gap: 6px; font-size: 13px; color: var(--text-muted); }
.m-theme-dot { width: 14px; height: 14px; border-radius: 50%; box-shadow: 0 0 0 1.5px var(--border); }
/* ---- folder colours ---- */
.mf-line > .mf-color { flex: none; width: 46px; display: flex; align-items: center; justify-content: center; padding: 0 0 0 6px; border: none !important; background: transparent; color: var(--chip, var(--text-muted)); cursor: pointer; }
.mf-line > .mf-color svg { fill: color-mix(in srgb, var(--chip, transparent) 30%, transparent); }
.mf-line > .mf-color:active { transform: scale(0.9); }
.mf-line > .mf-color + .mf-row { padding-left: 4px; }
.fc-grid { grid-template-columns: repeat(7, 1fr) !important; gap: 10px 6px !important; padding: 0 4px 10px !important; }
.fc-grid .fc-swatch { width: 40px; height: 40px; border-width: 0; }
.fc-grid .fc-swatch[aria-checked="true"] { box-shadow: 0 0 0 3px var(--menu-bg, var(--panel)), 0 0 0 5px var(--sw); }
.fc-custom { position: relative; overflow: hidden; background: var(--sw, conic-gradient(#ef4444, #f59e0b, #22c55e, #06b6d4, #6366f1, #ec4899, #ef4444)) !important; }
.fc-custom input[type="color"] { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; cursor: pointer; border: none; padding: 0; }
.fc-auto { display: inline-flex; align-items: center; gap: 6px; align-self: center; min-height: 40px; padding: 0 14px; border: none; border-radius: 999px; background: none; color: var(--text-muted); font: inherit; font-size: 14px; cursor: pointer; }
.fc-auto[aria-pressed="true"] { color: var(--text); font-weight: 600; }
/* ---- narrow phones: pickers shrink to fit instead of spilling off the edge ---- */
.th-grid { gap: clamp(5px, 2vw, 10px); }
.th-card { min-width: 0; }
.th-mini { max-width: 92px; }
.th-name { max-width: 100%; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; font-size: clamp(11px, 3.4vw, 12.5px); }
.fc-grid { grid-template-columns: repeat(7, minmax(0, 1fr)) !important; }
.fc-grid .fc-swatch { width: 100%; max-width: 44px; height: auto; aspect-ratio: 1 / 1; min-width: 0; }
@media (max-width: 349px) {
  .fc-grid { grid-template-columns: repeat(5, minmax(0, 1fr)) !important; gap: 12px 8px !important; }
  .th-sheet, .fc-sheet { padding-left: 10px; padding-right: 10px; }
  .th-mini { border-radius: 10px; padding-top: 8px; }
  .th-mini-page { gap: 4px; padding: 6px 5px; }
}

/* ---- writing buddy ---- */
.wb { position: fixed; z-index: 60; touch-action: none; user-select: none; -webkit-user-select: none; -webkit-touch-callout: none; }
.wb-body { width: 100%; height: 100%; background-repeat: no-repeat; cursor: grab; filter: drop-shadow(0 4px 6px rgba(0, 0, 0, 0.22)); -webkit-tap-highlight-color: transparent; transition: transform 0.15s; }
.wb.is-dragging .wb-body { cursor: grabbing; transform: scale(1.1) rotate(-4deg); filter: drop-shadow(0 10px 12px rgba(0, 0, 0, 0.3)); }
.wb-body:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; border-radius: 16px; }
.wb-hop { animation: wb-hop 0.45s cubic-bezier(0.3, 1.6, 0.5, 1); }
@keyframes wb-hop { 0% { transform: translateY(0) scale(1); } 30% { transform: translateY(-14px) scale(1.06, 0.96); } 60% { transform: translateY(0) scale(1.04, 0.94); } 100% { transform: none; } }
.wb-hint {
  position: absolute; bottom: calc(100% + 6px); left: 0; width: max-content; max-width: 190px; padding: 7px 11px; border-radius: 12px;
  background: var(--menu-bg, var(--panel)); color: var(--text); font-size: 13px; font-weight: 600; line-height: 1.3;
  box-shadow: 0 6px 18px rgba(0, 0, 0, 0.22); pointer-events: none; animation: sheet-fade 0.2s ease-out;
}
.wb-hint-left { left: auto; right: 0; }
@media (prefers-reduced-motion: reduce) { .wb-hop { animation: none; } .wb-body { transition: none; } }

/* ---- home cat ---- */
.hc { position: fixed; left: 0; top: 0; z-index: 55; touch-action: none; user-select: none; -webkit-user-select: none; -webkit-touch-callout: none; will-change: transform; }
.hc-hop { width: 100%; height: 100%; transform-origin: 50% 100%; }
.hc-hop.on { animation: hc-hop 0.5s cubic-bezier(0.3, 1.6, 0.5, 1); }
@keyframes hc-hop { 0% { transform: none; } 30% { transform: translateY(-12px) scale(1.05, 0.95); } 60% { transform: scale(1.08, 0.9); } 100% { transform: none; } }
.hc-body { width: 100%; height: 100%; background-repeat: no-repeat; cursor: grab; filter: drop-shadow(0 3px 4px rgba(0, 0, 0, 0.25)); -webkit-tap-highlight-color: transparent; }
.hc.is-held .hc-hop { transform: rotate(-8deg) scale(1.08); transition: transform 0.12s; }
.hc.is-held .hc-body { cursor: grabbing; filter: drop-shadow(0 12px 12px rgba(0, 0, 0, 0.3)); }
.hc-body:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; border-radius: 14px; }
.hc-hint, .hc-purr {
  position: absolute; bottom: calc(100% + 6px); left: 0; width: max-content; max-width: 180px; padding: 7px 11px; border-radius: 12px;
  background: var(--menu-bg, var(--panel)); color: var(--text); font-size: 13px; font-weight: 600; line-height: 1.3;
  box-shadow: 0 6px 18px rgba(0, 0, 0, 0.22); pointer-events: none; animation: sheet-fade 0.2s ease-out;
}
.hc.hc-right .hc-hint, .hc.hc-right .hc-purr { left: auto; right: 0; }
.hc.hc-low .hc-hint { bottom: auto; top: calc(100% + 6px); }
.hc.hc-low .hc-purr { bottom: auto; top: calc(100% + 10px); }
.hc-purr { bottom: calc(100% + 26px); animation: hc-purr 1.3s ease-out forwards; }
@keyframes hc-purr { 0% { opacity: 0; transform: translateY(6px); } 15%, 75% { opacity: 1; transform: none; } 100% { opacity: 0; transform: translateY(-6px); } }
.hc-heart { position: absolute; bottom: 70%; margin-left: -7px; color: #ff5c8a; font-size: 18px; line-height: 1; pointer-events: none; opacity: 0; text-shadow: 0 1px 2px rgba(0, 0, 0, 0.25); animation: hc-heart 1s ease-out forwards; }
@keyframes hc-heart { 0% { opacity: 0; transform: translateY(0) scale(0.6); } 20% { opacity: 1; transform: translateY(-8px) scale(1.1); } 100% { opacity: 0; transform: translateY(-46px) scale(0.9); } }
@media (prefers-reduced-motion: reduce) { .hc-hop.on { animation: none; } .hc.is-held .hc-hop { transition: none; } }

/* ---- home cat settings sheet (shares the .bs-* look) ---- */
.cs-list { display: flex; flex-direction: column; gap: 2px; }
.cs-opt { min-height: 52px; }
.cs-opt:disabled .bs-row-text { opacity: 1; }
.cs-radio { flex: none; display: grid; place-items: center; width: 24px; height: 24px; border-radius: 50%; border: 2px solid var(--border-strong, rgba(127, 127, 127, 0.45)); color: #fff; }
.cs-opt.on .cs-radio { background: var(--accent); border-color: var(--accent); }
.cs-seg { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 6px; padding: 0 4px; }
.cs-seg-opt { display: flex; flex-direction: column; align-items: center; gap: 7px; min-height: 60px; padding: 10px 4px 8px; border: 2px solid transparent; border-radius: 14px; background: var(--hover, rgba(127, 127, 127, 0.1)); color: var(--text); font: inherit; font-size: 13px; font-weight: 600; cursor: pointer; }
.cs-seg-opt.on { border-color: var(--accent); background: color-mix(in srgb, var(--accent) 12%, transparent); }
.cs-seg-opt:disabled { cursor: default; }
.cs-seg-opt:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; }
.cs-strip { position: relative; display: block; width: 100%; max-width: 54px; height: 10px; border-radius: 5px; background: var(--border-strong, rgba(127, 127, 127, 0.3)); overflow: hidden; }
.cs-strip-zone { position: absolute; top: 0; bottom: 0; border-radius: 5px; background: var(--accent); }
.cs-strip-zone.z-all { left: 0; right: 0; }
.cs-strip-zone.z-left { left: 0; width: 40%; }
.cs-strip-zone.z-middle { left: 30%; width: 40%; }
.cs-strip-zone.z-right { right: 0; width: 40%; }
.cs-strip-zone.is-spot { width: 10px; }
.cs-strip-zone.is-spot.z-all, .cs-strip-zone.is-spot.z-middle { left: calc(50% - 5px); right: auto; }
.cs-note { margin: 0 10px 4px; font-size: 12.5px; line-height: 1.35; opacity: 0.7; }
@media (max-width: 340px) { .cs-seg { gap: 4px; padding: 0; } .cs-seg-opt { font-size: 12px; padding: 9px 2px 7px; } }

/* ---- writing buddy settings sheet ---- */
.bs-body { display: flex; flex-direction: column; gap: 6px; overflow-y: auto; overscroll-behavior: contain; padding: 0 2px 4px; }
.bs-group { display: flex; flex-direction: column; gap: 6px; transition: opacity 0.15s; }
.bs-group.is-off { opacity: 0.45; }
.bs-row { display: flex; align-items: center; gap: 12px; width: 100%; min-height: 56px; padding: 8px 10px; border: 0; border-radius: 14px; background: transparent; color: var(--text); font: inherit; text-align: left; cursor: pointer; }
.bs-row:hover:not(:disabled), .bs-row:active:not(:disabled) { background: var(--hover, rgba(127, 127, 127, 0.12)); }
.bs-row:disabled { cursor: default; }
.bs-row:focus-visible, .bs-size-opt:focus-visible { outline: 2px solid var(--accent); outline-offset: -2px; }
.bs-row-text { display: flex; flex-direction: column; flex: 1; min-width: 0; gap: 2px; }
.bs-row-name { font-size: 15px; font-weight: 600; }
.bs-row-sub { font-size: 12.5px; color: var(--muted, var(--text)); opacity: 0.75; line-height: 1.3; }
.bs-switch { position: relative; flex: none; width: 44px; height: 26px; border-radius: 999px; background: var(--border-strong, rgba(127, 127, 127, 0.45)); transition: background-color 0.15s; }
.bs-switch > span { position: absolute; top: 3px; left: 3px; width: 20px; height: 20px; border-radius: 50%; background: #fff; box-shadow: 0 1px 3px rgba(0, 0, 0, 0.3); transition: transform 0.15s; }
.bs-row.on .bs-switch { background: var(--accent); }
.bs-row.on .bs-switch > span { transform: translateX(18px); }
.bs-label { margin: 6px 10px 0; font-size: 12px; font-weight: 700; letter-spacing: 0.04em; text-transform: uppercase; opacity: 0.65; }
.bs-size { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 8px; padding: 0 4px; }
.bs-size-opt { display: flex; flex-direction: column; align-items: center; justify-content: flex-end; gap: 6px; min-height: 84px; padding: 8px 4px; border: 2px solid transparent; border-radius: 16px; background: var(--hover, rgba(127, 127, 127, 0.1)); color: var(--text); font: inherit; font-size: 13.5px; font-weight: 600; cursor: pointer; }
.bs-size-opt.on { border-color: var(--accent); background: color-mix(in srgb, var(--accent) 12%, transparent); }
.bs-size-opt:disabled { cursor: default; }
.bs-size-pic { display: block; flex: none; background-repeat: no-repeat; background-position: 0 0; }
@media (max-width: 340px) { .bs-size { gap: 6px; padding: 0; } .bs-size-opt { min-height: 76px; font-size: 12.5px; } .bs-row-sub { font-size: 12px; } }
@media (prefers-reduced-motion: reduce) { .bs-switch, .bs-switch > span, .bs-group { transition: none; } }

/* ================= MOTION: smooth screens, menus and taps ================= */
.app { --ease-out: cubic-bezier(0.22, 1, 0.36, 1); --ease-in: cubic-bezier(0.55, 0, 0.75, 0.2); --ease-spring: cubic-bezier(0.34, 1.4, 0.64, 1); }
.presence { display: contents; }
.presence.is-closing > * { pointer-events: none; }

/* moving between home and an entry: the entry slides in, home slides back */
@keyframes ws-screen-in { from { opacity: 0; transform: translate3d(0, 10px, 0); } to { opacity: 1; transform: none; } }
@keyframes ws-push-in { from { opacity: 0; transform: translate3d(34px, 0, 0); } to { opacity: 1; transform: none; } }
@keyframes ws-pop-in { from { opacity: 0; transform: translate3d(-26px, 0, 0); } to { opacity: 1; transform: none; } }
.device.is-desktop .editor-layout { animation: ws-screen-in 0.32s var(--ease-out) backwards; }
.device.is-desktop .home-layout { animation: ws-fade 0.26s var(--ease-out) backwards; }
.device.is-mobile .editor-layout { animation: ws-push-in 0.34s var(--ease-out) backwards; }
.device.is-mobile .home-layout { animation: ws-pop-in 0.3s var(--ease-out) backwards; }

/* changing list (All entries, Favorites, a folder...) and switching Entries / Folders on the phone */
@keyframes ws-swap-in { from { opacity: 0; transform: translate3d(0, 8px, 0); } to { opacity: 1; transform: none; } }
@keyframes ws-seg-right { from { opacity: 0; transform: translate3d(22px, 0, 0); } to { opacity: 1; transform: none; } }
@keyframes ws-seg-left { from { opacity: 0; transform: translate3d(-22px, 0, 0); } to { opacity: 1; transform: none; } }
.card-grid { animation: ws-swap-in 0.28s var(--ease-out) backwards; }
.note-card { animation: ws-rise 0.34s var(--ease-out) backwards; }
:where(.device.is-mobile) .home-main:not(.seg-folders) .card-grid { animation: ws-seg-left 0.3s var(--ease-out) backwards; }
:where(.device.is-mobile) .seg-folders .m-folders { animation: ws-seg-right 0.3s var(--ease-out) backwards; }
.mf-quick-item, .mf-line { animation: ws-rise 0.32s var(--ease-out) backwards; }
.mf-quick-item:nth-child(2), .mf-line:nth-child(2) { animation-delay: 0.03s; }
.mf-quick-item:nth-child(3), .mf-line:nth-child(3) { animation-delay: 0.06s; }
.mf-quick-item:nth-child(4), .mf-line:nth-child(4) { animation-delay: 0.09s; }
.mf-line:nth-child(n+5) { animation-delay: 0.12s; }

/* Entries / Folders tabs: the underline slides across instead of jumping */
:where(.device.is-mobile) .m-tabs { position: relative; }
:where(.device.is-mobile) .m-tab, :where(.device.is-mobile) .m-tab.on { border-bottom-color: transparent; transition: color 0.2s ease; }
:where(.device.is-mobile) .m-tabs::after {
  content: ''; position: absolute; left: 0; bottom: -1px; width: 50%; height: 2px; border-radius: 2px;
  background: var(--m-tab-ink, var(--text)); transform: translateX(0); transition: transform 0.32s var(--ease-out);
}
:where(.device.is-mobile) .m-tabs.on-right::after { transform: translateX(100%); }
:where(.device.is-mobile) .app.diary .m-tabs { --m-tab-ink: #fdf3ec; }
:where(.device.is-mobile) .app.diary .m-tab.on { border-bottom-color: transparent; }
.device.is-mobile .app.cloud .m-tabs::after { display: none; }
.device.is-mobile .app.cloud .m-tab { transition: background-color 0.22s ease, color 0.22s ease, box-shadow 0.22s ease; }

/* editor ribbon tabs and the phone formatting tabs: the new panel fades in */
@keyframes ws-panel-in { from { opacity: 0; transform: translate3d(0, 4px, 0); } to { opacity: 1; transform: none; } }
.word-ribbon-body, .m-sheet-body { animation: ws-panel-in 0.22s var(--ease-out) backwards; }

/* menus pop open from their button and shrink away when they close */
@keyframes ws-menu-in { from { opacity: 0; transform: translateY(-6px) scale(0.96); } to { opacity: 1; transform: none; } }
@keyframes ws-menu-out { from { opacity: 1; transform: none; } to { opacity: 0; transform: translateY(-4px) scale(0.97); } }
.kebab-dropdown, .card-submenu, .ribbon-pop, :where(.device.is-mobile) .m-word-menu { animation: ws-menu-in 0.2s var(--ease-out); }
:where(.device.is-mobile) .m-word-menu { transform-origin: top right; }
.ribbon-pop { transform-origin: top left; }
.presence.is-closing > .kebab-dropdown, .presence.is-closing > .card-submenu, .presence.is-closing > .ribbon-pop, .presence.is-closing > .m-word-menu,
.presence.is-closing > .photo-picker, .presence.is-closing > [role="menu"] { animation: ws-menu-out 0.16s var(--ease-in) forwards; }

/* bottom sheets glide up, and back down when closed */
@keyframes ws-sheet-up { from { transform: translate3d(0, 100%, 0); } to { transform: none; } }
@keyframes ws-sheet-down { from { transform: none; opacity: 1; } to { transform: translate3d(0, 60%, 0); opacity: 0; } }
@keyframes ws-fade-out { from { opacity: 1; } to { opacity: 0; } }
@keyframes ws-pop { from { opacity: 0; transform: scale(0.94) translateY(8px); } to { opacity: 1; transform: none; } }
@keyframes ws-pop-out { from { opacity: 1; transform: none; } to { opacity: 0; transform: scale(0.96) translateY(6px); } }
.sheet-scrim { animation: sheet-fade 0.24s ease-out; }
.sheet { animation: ws-sheet-up 0.38s var(--ease-out); }
.presence.is-closing > .sheet-scrim { animation: ws-fade-out 0.19s ease-in forwards; }
.presence.is-closing > .sheet-scrim > .sheet { animation: ws-sheet-down 0.19s var(--ease-in) forwards; }
@media (min-width: 700px) {
  .sheet { animation: ws-pop 0.26s var(--ease-out); }
  .presence.is-closing > .sheet-scrim > .sheet { animation: ws-pop-out 0.17s var(--ease-in) forwards; }
}
.device.is-mobile .m-sheet { animation: ws-sheet-up 0.34s var(--ease-out); }
.device.is-mobile .presence.is-closing > .m-sheet { z-index: 0; animation: ws-sheet-down 0.17s var(--ease-in) forwards; }

/* dialogs */
.dlg-backdrop { animation: sheet-fade 0.2s ease-out; }
.dlg { animation: ws-pop 0.26s var(--ease-out); }
.presence.is-closing > .dlg-backdrop { animation: ws-fade-out 0.17s ease-in forwards; }
.presence.is-closing > .dlg-backdrop > .dlg { animation: ws-pop-out 0.17s var(--ease-in) forwards; }

/* toasts spring in */
.toast { animation: ws-pop 0.3s var(--ease-spring); }

/* taps and clicks: buttons give a little press */
.app .m-icon-btn, .app .m-pill-btn, .app .m-btn, .app .dlg-btn, .app .fc-done, .app .fc-auto, .app .th-card, .app .fc-swatch,
.app .word-return-btn, .app .kebab-btn, .app .folder-add-btn, .app .new-page-btn, .app .zoom-btn, .app .selection-action, .app .selection-cancel,
.app .m-sheet-close, .app .m-tab, .app .rail-profile, .app .sheet-row, .app .mf-row, .app .rail-nav-item {
  -webkit-tap-highlight-color: transparent; touch-action: manipulation;
  transition: background-color 0.18s ease, color 0.18s ease, border-color 0.18s ease, box-shadow 0.2s ease, opacity 0.18s ease, transform 0.18s var(--ease-out);
}
.app .m-icon-btn:active:not(:disabled), .app .m-pill-btn:active:not(:disabled), .app .m-btn:active:not(:disabled), .app .dlg-btn:active:not(:disabled),
.app .fc-done:active, .app .fc-auto:active, .app .th-card:active, .app .fc-swatch:active, .app .word-return-btn:active, .app .kebab-btn:active,
.app .folder-add-btn:active, .app .new-page-btn:active, .app .zoom-btn:active:not(:disabled), .app .selection-action:active:not(:disabled),
.app .selection-cancel:active, .app .m-sheet-close:active { transform: scale(0.94); }
.app .rail-nav-item:active, .app .sheet-row:active:not(:disabled), .app .mf-row:active, .app .rail-profile:active,
.app .m-word-menu button:active, .app .kebab-dropdown button:active, .app .ribbon-pop-item:active { transform: scale(0.98); }
.app .fab-new-note { transition: transform 0.24s var(--ease-spring), box-shadow 0.22s ease, background-color 0.18s ease; }
.app .fab-new-note:hover { transform: translateY(-2px); }
.app .fab-new-note:active { transform: scale(0.94); }
@keyframes ws-fab-in { from { opacity: 0; transform: translateY(18px) scale(0.9); } to { opacity: 1; transform: none; } }
.home-main:not(.seg-folders) .fab-new-note { animation: ws-fab-in 0.42s var(--ease-spring) 0.08s backwards; }

/* side menu: labels fade as it opens and closes */
.rail { transition: width 0.28s var(--ease-out); }
.rail-nav-label, .rail-nav-count, .rail-profile-info { transition: opacity 0.2s ease; }

/* keyboard users always see where they are */
.app :focus-visible { outline-offset: 2px; }
.app button:focus-visible, .app [role="tab"]:focus-visible, .app a:focus-visible { outline: 2px solid var(--accent, #6366f1); }

/* scrolling */
.home-main, .rail-scroll, .sheet-list, .m-sheet-body { scroll-behavior: smooth; }

@media (prefers-reduced-motion: reduce) {
  .app *, .app *::before, .app *::after { animation-duration: 0.01ms !important; animation-delay: 0s !important; transition-duration: 0.01ms !important; scroll-behavior: auto !important; }
}

`

export default App

