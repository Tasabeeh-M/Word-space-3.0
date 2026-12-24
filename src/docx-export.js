// Turns an entry's pages (HTML from the editor) into a real Word .docx file.
// Loaded on demand, so the app doesn't carry the docx library until someone exports.
import {
  AlignmentType, BorderStyle, CommentRangeEnd, CommentRangeStart, CommentReference, Document, ExternalHyperlink,
  HeadingLevel, ImageRun, LevelFormat, Packer, PageOrientation, Paragraph, ShadingType, Table, TableCell, TableRow,
  TextRun, WidthType,
} from 'docx'

const BLOCKS = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'LI', 'TABLE', 'BLOCKQUOTE', 'HR', 'PRE', 'SECTION', 'ARTICLE', 'FIGURE', 'HEADER', 'FOOTER'])
const HEADINGS = { H1: HeadingLevel.HEADING_1, H2: HeadingLevel.HEADING_2, H3: HeadingLevel.HEADING_3, H4: HeadingLevel.HEADING_3, H5: HeadingLevel.HEADING_3, H6: HeadingLevel.HEADING_3 }
const FONT_ATTR_PT = { 1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 32 } // matches the size menu in the editor
const BULLETS = ['\u2022', '\u25E6', '\u25AA']
const ORDERED = [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN]
const DEFAULT_PX = 19 // the editor's body text size
const px = (v) => Math.round(parseFloat(v) * 15) // CSS px -> twips

let colorCanvas
function toHex(css) {
  if (!css) return undefined
  colorCanvas ||= document.createElement('canvas').getContext('2d')
  colorCanvas.fillStyle = '#010203'
  colorCanvas.fillStyle = css
  const v = colorCanvas.fillStyle
  if (v === '#010203' && !/^#?010203$/i.test(css.trim())) return undefined
  if (v.startsWith('#')) return v.slice(1).toUpperCase()
  const m = v.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/)
  if (!m || (m[4] !== undefined && parseFloat(m[4]) === 0)) return undefined
  return [m[1], m[2], m[3]].map(n => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase()
}

const firstFamily = (css) => css?.split(',')[0].replace(/["']/g, '').trim() || undefined

function sizeOf(value) {
  const m = /^([\d.]+)(px|pt)$/.exec((value || '').trim())
  if (!m) return undefined
  return Math.round(parseFloat(m[1]) * (m[2] === 'px' ? 1.5 : 2)) // half-points
}

// ---- pictures: decoded up front, because reading them is asynchronous ----
const loadImage = (src) => new Promise((resolve, reject) => {
  const img = new Image()
  img.onload = () => resolve(img)
  img.onerror = reject
  img.src = src
})

async function readPicture(el, maxWidth) {
  const src = el.getAttribute('src') || ''
  if (!src.startsWith('data:image/')) return null // pictures from the web can't be read reliably
  try {
    const img = await loadImage(src)
    let width = parseFloat(el.getAttribute('width') || el.style.width) || img.naturalWidth
    let height = parseFloat(el.getAttribute('height') || el.style.height) || (width * img.naturalHeight) / img.naturalWidth
    if (el.style.width && !el.style.height) height = (width * img.naturalHeight) / img.naturalWidth
    if (width > maxWidth) { height = (height * maxWidth) / width; width = maxWidth }
    const kind = /^data:image\/(png|jpe?g|gif|bmp)[;,]/i.exec(src)?.[1]?.toLowerCase().replace('jpeg', 'jpg')
    let data
    let type = kind
    if (kind) {
      const bin = atob(src.slice(src.indexOf(',') + 1))
      data = Uint8Array.from(bin, c => c.charCodeAt(0))
    } else { // webp, svg and friends: Word wants png
      const canvas = document.createElement('canvas')
      canvas.width = img.naturalWidth || 300
      canvas.height = img.naturalHeight || 150
      canvas.getContext('2d').drawImage(img, 0, 0)
      const png = canvas.toDataURL('image/png')
      data = Uint8Array.from(atob(png.slice(png.indexOf(',') + 1)), c => c.charCodeAt(0))
      type = 'png'
    }
    return { type, data, width: Math.max(1, Math.round(width)), height: Math.max(1, Math.round(height)) }
  } catch { return null }
}

// ---- converting one page of HTML ----
function makeConverter(pictures, state) {
  const inlineRuns = (node, fmt, out) => {
    if (node.nodeType === 3) {
      const text = node.nodeValue.replace(/[\u200b\r\n\t]+/g, ' ').replace(/ {2,}/g, ' ')
      if (text) out.push(new TextRun({ text, ...fmt }))
      return
    }
    if (node.nodeType !== 1) return
    const tag = node.tagName
    if (tag === 'BR') { out.push(new TextRun({ break: 1 })); return }
    if (tag === 'IMG') {
      const pic = pictures.get(node)
      if (pic) out.push(new ImageRun({ type: pic.type, data: pic.data, transformation: { width: pic.width, height: pic.height }, altText: { name: 'Picture', description: node.getAttribute('alt') || 'Picture', title: 'Picture' } }))
      else if (node.getAttribute('alt')) out.push(new TextRun({ text: `[${node.getAttribute('alt')}]`, ...fmt }))
      return
    }
    if (['STYLE', 'SCRIPT', 'TEMPLATE'].includes(tag)) return
    const next = { ...fmt }
    const st = node.style || {}
    if (tag === 'B' || tag === 'STRONG' || /^(bold|[6-9]00)$/.test(st.fontWeight)) next.bold = true
    if (tag === 'I' || tag === 'EM' || st.fontStyle === 'italic') next.italics = true
    const deco = st.textDecorationLine || st.textDecoration || ''
    if (tag === 'U' || /underline/.test(deco)) next.underline = {}
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL' || /line-through/.test(deco)) next.strike = true
    if (tag === 'SUB') next.subScript = true
    if (tag === 'SUP') next.superScript = true
    if (tag === 'CODE' || tag === 'KBD') next.font = 'Courier New'
    if (tag === 'FONT') {
      const color = toHex(node.getAttribute('color'))
      if (color) next.color = color
      if (node.getAttribute('face')) next.font = firstFamily(node.getAttribute('face'))
      const pt = FONT_ATTR_PT[node.getAttribute('size')]
      if (pt) next.size = pt * 2
    }
    const color = toHex(st.color)
    if (color) next.color = color
    const family = firstFamily(st.fontFamily)
    if (family) next.font = family
    const size = sizeOf(st.fontSize)
    if (size) next.size = size
    const fill = toHex(st.backgroundColor) || (tag === 'MARK' ? 'FFF176' : undefined)
    if (fill) next.shading = { type: ShadingType.CLEAR, fill, color: 'auto' }

    const kids = []
    const walk = () => node.childNodes.forEach(c => inlineRuns(c, tag === 'A' ? { ...next, color: next.color || '0563C1', underline: next.underline || {} } : next, kids))
    if (tag === 'MARK' && node.classList.contains('doc-comment') && node.title) { // a note on highlighted text becomes a Word comment
      const id = state.comments.length
      state.comments.push({ id, author: state.author, date: new Date(), children: [new Paragraph({ children: [new TextRun(node.title)] })] })
      out.push(new CommentRangeStart(id))
      walk()
      kids.forEach(k => out.push(k))
      out.push(new CommentRangeEnd(id), new TextRun({ children: [new CommentReference(id)] }))
      return
    }
    walk()
    const href = tag === 'A' ? node.getAttribute('href') : null
    if (href && /^(https?:|mailto:|tel:)/i.test(href)) out.push(new ExternalHyperlink({ link: href, children: kids }))
    else kids.forEach(k => out.push(k))
  }

  const alignOf = (el) => {
    const a = (el.style?.textAlign || el.getAttribute('align') || '').toLowerCase()
    return { center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED, left: AlignmentType.LEFT }[a]
  }

  // Walks the children of a container: inline things gather into paragraphs, block things start new ones.
  const blocks = (nodes, fmt, ctx = {}) => {
    const out = []
    let runs = []
    const holder = ctx.numbering ? { num: ctx.numbering } : { num: null }
    const flush = (el, force = false) => {
      if (!runs.length && !force) return
      const props = { children: runs }
      const a = ctx.align || (el && alignOf(el))
      if (a) props.alignment = a
      if (ctx.heading) props.heading = ctx.heading
      if (ctx.indent) props.indent = { left: ctx.indent }
      if (ctx.quote) { props.indent = { left: 720 }; props.border = { left: { style: BorderStyle.SINGLE, size: 12, space: 8, color: '9CA3AF' } } }
      if (holder.num) { props.numbering = holder.num; holder.num = null }
      if (ctx.pageBreak) { props.pageBreakBefore = true; ctx.pageBreak = false }
      out.push(new Paragraph(props))
      runs = []
    }
    const textOnly = (n) => n.nodeType === 3 && !n.nodeValue.replace(/[\s\u200b]/g, '')
    nodes.forEach((node) => {
      if (node.nodeType === 3) {
        if (runs.length) inlineRuns(node, fmt, runs)
        else if (!textOnly(node)) inlineRuns({ nodeType: 3, nodeValue: node.nodeValue.replace(/^\s+/, '') }, fmt, runs) // no space at the start of a line
        return
      }
      if (node.nodeType !== 1) return
      const tag = node.tagName
      if (!BLOCKS.has(tag)) { inlineRuns(node, fmt, runs); return }
      flush(null)
      const st = node.style || {}
      if (/always|page/.test(st.pageBreakBefore || st.breakBefore || '')) ctx = { ...ctx, pageBreak: true }
      const sub = { ...ctx, numbering: holder.num }
      holder.num = null
      const own = alignOf(node)
      if (own) sub.align = own
      const ml = parseFloat(st.marginLeft) || parseFloat(st.paddingLeft)
      if (ml > 0 && !['UL', 'OL', 'LI'].includes(tag)) sub.indent = (ctx.indent || 0) + px(ml)
      if (tag in HEADINGS) {
        out.push(...blocks(node.childNodes, { ...fmt, bold: true }, { ...sub, heading: HEADINGS[tag] }))
      } else if (tag === 'UL' || tag === 'OL') {
        out.push(...listBlocks(node, fmt, sub))
      } else if (tag === 'TABLE') {
        out.push(tableBlock(node, fmt))
      } else if (tag === 'HR') {
        out.push(new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, space: 1, color: '9CA3AF' } }, children: [] }))
      } else if (tag === 'BLOCKQUOTE') {
        out.push(...blocks(node.childNodes, { ...fmt, italics: true }, { ...sub, quote: true }))
      } else if (tag === 'PRE') {
        out.push(...blocks(node.childNodes, { ...fmt, font: 'Courier New' }, sub))
      } else if (tag === 'P' || tag === 'LI') {
        const inner = blocks(node.childNodes, fmt, sub)
        out.push(...(inner.length ? inner : blocks([], fmt, sub).concat(new Paragraph({ children: [] }))))
      } else { // div and friends
        const inner = blocks(node.childNodes, fmt, sub)
        if (!inner.length && node.textContent === '' && !node.querySelector('img')) { if (node.style?.pageBreakBefore) out.push(new Paragraph({ children: [], pageBreakBefore: true })) }
        else out.push(...inner)
      }
      ctx.pageBreak = false
    })
    flush(null)
    return out
  }

  const listBlocks = (list, fmt, ctx) => {
    const ordered = list.tagName === 'OL'
    const depth = ctx.listDepth ?? 0
    const reference = ordered ? `ol-${state.counter++}` : 'bullets'
    if (ordered) state.orderedRefs.push(reference)
    const out = []
    Array.from(list.children).forEach((li) => {
      if (li.tagName !== 'LI') return
      const body = Array.from(li.childNodes)
      const nested = body.filter(n => n.nodeType === 1 && (n.tagName === 'UL' || n.tagName === 'OL'))
      const rest = body.filter(n => !nested.includes(n))
      const numbering = { reference, level: Math.min(depth, 8) }
      const own = blocks(rest, fmt, { ...ctx, numbering, listDepth: depth })
      out.push(...(own.length ? own : [new Paragraph({ numbering, children: [] })]))
      nested.forEach(n => out.push(...listBlocks(n, fmt, { ...ctx, numbering: null, listDepth: depth + 1 })))
    })
    return out
  }

  const tableBlock = (table, fmt) => {
    const rows = Array.from(table.querySelectorAll('tr')).filter(tr => tr.closest('table') === table)
    const cols = Math.max(1, ...rows.map(tr => Array.from(tr.children).reduce((n, c) => n + (parseInt(c.getAttribute('colspan'), 10) || 1), 0)))
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: rows.map(tr => new TableRow({
        children: Array.from(tr.children).filter(c => /^T[DH]$/.test(c.tagName)).map((cell) => {
          const children = blocks(cell.childNodes, cell.tagName === 'TH' ? { ...fmt, bold: true } : fmt)
          const fill = toHex(cell.style?.backgroundColor || cell.getAttribute('bgcolor'))
          return new TableCell({
            children: children.length ? children : [new Paragraph({ children: [] })],
            columnSpan: parseInt(cell.getAttribute('colspan'), 10) || undefined,
            rowSpan: parseInt(cell.getAttribute('rowspan'), 10) || undefined,
            shading: fill ? { type: ShadingType.CLEAR, fill, color: 'auto' } : undefined,
            width: { size: Math.floor(100 / cols), type: WidthType.PERCENTAGE },
          })
        }),
      })),
    })
  }

  return { blocks }
}

/**
 * @param {string} title
 * @param {string[]} pages  the HTML of each page
 * @param {{orientation?: string, font?: string, author?: string}} opts
 * @returns {Promise<Blob>}
 */
export async function htmlToDocxBlob(title, pages, opts = {}) {
  const landscape = opts.orientation === 'landscape'
  const parsed = pages.map(html => new DOMParser().parseFromString(`<body>${html || ''}</body>`, 'text/html').body)
  const pictures = new Map()
  const maxWidth = landscape ? 864 : 624 // the page width minus one-inch margins, in px
  for (const body of parsed) for (const img of body.querySelectorAll('img')) {
    const pic = await readPicture(img, maxWidth)
    if (pic) pictures.set(img, pic)
  }

  const state = { comments: [], counter: 0, orderedRefs: [], author: opts.author || 'Word Space' }
  const { blocks } = makeConverter(pictures, state)
  const font = firstFamily(opts.font) || 'Calibri'
  const bodySize = Math.round(DEFAULT_PX * 1.5)
  const base = {}

  const sections = parsed.map((body, i) => {
    const children = blocks(Array.from(body.childNodes), base)
    if (i === 0) children.unshift(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun(title || 'Untitled')] }))
    return {
      properties: { page: { size: { width: 12240, height: 15840, orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      children: children.length ? children : [new Paragraph({ children: [] })],
    }
  })

  const levels = (formats, bullet) => Array.from({ length: 9 }, (_, level) => ({
    level,
    format: bullet ? LevelFormat.BULLET : formats[level % formats.length],
    text: bullet ? BULLETS[level % BULLETS.length] : `%${level + 1}.`,
    alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
  }))
  const heading = (id, name, sizePx) => ({ id, name, basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { bold: true, size: Math.round(sizePx * 1.5), color: '111827', font }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true } })

  const doc = new Document({
    creator: state.author,
    title: title || 'Untitled',
    styles: {
      default: { document: { run: { font, size: bodySize }, paragraph: { spacing: { line: 360, after: 160 } } } },
      paragraphStyles: [
        heading('Heading1', 'Heading 1', 28), heading('Heading2', 'Heading 2', 23), heading('Heading3', 'Heading 3', 19),
        { ...heading('Title', 'Title', 34), run: { bold: true, size: 68, color: '111827', font }, paragraph: { spacing: { after: 280 } } },
      ],
    },
    numbering: { config: [{ reference: 'bullets', levels: levels(null, true) }, ...state.orderedRefs.map(reference => ({ reference, levels: levels(ORDERED, false) }))] },
    comments: state.comments.length ? { children: state.comments } : undefined,
    sections,
  })
  return Packer.toBlob(doc)
}
