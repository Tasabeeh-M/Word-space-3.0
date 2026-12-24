// Builds a real .pdf file in the browser.
//
// Each page is laid out on A4 by the browser itself and drawn to an image, so every language (Korean, Arabic,
// emoji...) looks exactly like it does in the app. On top of each image goes an invisible text layer, placed
// word by word over the picture, so the PDF's text can be selected, copied and searched.
// The file itself is assembled with the pdf-lib library.
import { PDFDocument, PDFString, PDFName } from 'pdf-lib'
import { GLYPHLESS_FONT_B64 } from './pdf-font.js'

const PX_W = 794 // A4 at 96 dpi
const PX_H = 1123
const PT_W = 595.28
const PT_H = 841.89
const PT_PER_PX = PT_W / PX_W
const MARGIN = 72
const COL_W = PX_W - MARGIN * 2
const COL_H = PX_H - MARGIN * 2
const GAP = 40
const SCALE = 2 // render at 2x so the picture stays sharp when zoomed
const MAX_PAGES = 300
const MAX_RUN_CHARS = 32 // shorter runs keep the invisible text lined up with the picture
const MAX_TEXT_CHARS = 400000

const CSS = `
.pdf-doc { column-width: ${COL_W}px; column-gap: ${GAP}px; column-fill: auto; box-sizing: border-box; margin: 0; padding: 0;
  font-family: Georgia, 'Times New Roman', 'Noto Serif', serif; font-size: 16px; line-height: 1.6; color: #1f1f1f; word-wrap: break-word; }
.pdf-doc h1 { font-size: 28px; line-height: 1.25; margin: 0 0 22px; }
.pdf-doc h2 { font-size: 22px; line-height: 1.3; margin: 18px 0 8px; }
.pdf-doc h3 { font-size: 18px; line-height: 1.3; margin: 14px 0 6px; }
.pdf-doc p { margin: 0 0 10px; }
.pdf-doc ul, .pdf-doc ol { margin: 0 0 10px; padding-left: 26px; }
.pdf-doc blockquote { margin: 0 0 10px; padding-left: 14px; border-left: 3px solid #c9c9c9; color: #444; }
.pdf-doc img { max-width: 100%; height: auto; break-inside: avoid; }
.pdf-doc table { border-collapse: collapse; width: 100%; margin: 0 0 10px; }
.pdf-doc td, .pdf-doc th { border: 1px solid #bdbdbd; padding: 4px 8px; vertical-align: top; }
.pdf-doc tr { break-inside: avoid; }
.pdf-doc h1, .pdf-doc h2, .pdf-doc h3 { break-after: avoid; }
.pdf-doc .pdf-break { break-before: column; height: 0; margin: 0; padding: 0; }
.pdf-doc mark { background: #fff1a8; color: inherit; }
`

const escapeText = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

function cleanBody(title, bodyHtml) {
  const holder = document.createElement('div')
  const withBreaks = String(bodyHtml || '').replace(/<(div|br)[^>]*page-break-before:\s*always[^>]*>(\s*<\/div>)?/gi, '<div class="pdf-break"></div>')
  holder.innerHTML = `<h1>${escapeText(title)}</h1>${withBreaks}`
  holder.querySelectorAll('script, style, iframe, video, audio, object, embed, link, [contenteditable]').forEach((n) => {
    if (n.hasAttribute && n.hasAttribute('contenteditable')) n.removeAttribute('contenteditable')
    else n.remove()
  })
  return { html: holder.innerHTML, xhtml: new XMLSerializer().serializeToString(holder) }
}

// Where every word sits, in page pixels. Measured on the laid-out text, so it matches the picture.
function collectRuns(doc) {
  const docRect = doc.getBoundingClientRect()
  const stride = COL_W + GAP
  const runs = []
  const range = document.createRange()
  const walker = document.createTreeWalker(doc, NodeFilter.SHOW_TEXT)
  let total = 0
  let node
  while ((node = walker.nextNode()) && total < MAX_TEXT_CHARS) {
    const parent = node.parentElement
    if (!parent || /^(SCRIPT|STYLE)$/.test(parent.tagName)) continue
    const text = node.nodeValue
    if (!text.trim()) continue
    let cur = null
    const flush = () => {
      if (cur && cur.text.trim()) runs.push(cur)
      cur = null
    }
    let i = 0
    for (const ch of text) {
      const start = i
      i += ch.length
      range.setStart(node, start)
      range.setEnd(node, i)
      const rects = range.getClientRects()
      if (!rects.length) continue // collapsed whitespace has no box
      const r = rects[0]
      if (r.width === 0 && r.height === 0) continue
      const isSpace = /\s/.test(ch)
      const sameLine = cur && Math.abs(r.top - cur.top) < cur.h * 0.5 && r.left - cur.right < cur.h * 2
      if (cur && !sameLine) flush()
      if (!cur) cur = { text: '', left: r.left, right: r.right, top: r.top, bottom: r.bottom, h: r.height, n: 0 }
      cur.text += isSpace ? ' ' : ch
      cur.n += 1
      cur.left = Math.min(cur.left, r.left)
      cur.right = Math.max(cur.right, r.right)
      cur.top = Math.min(cur.top, r.top)
      cur.bottom = Math.max(cur.bottom, r.bottom)
      cur.h = cur.bottom - cur.top
      total += 1
      if (isSpace || cur.n >= MAX_RUN_CHARS) flush() // the space stays at the end of its word, so copying keeps the spacing
    }
    flush()
  }
  return runs.map((r) => {
    const page = Math.max(0, Math.floor((r.left - docRect.left + 1) / stride))
    return { page, text: r.text, x: r.left - docRect.left - page * stride, y: r.top - docRect.top, w: r.right - r.left, h: r.bottom - r.top }
  })
}

async function layoutPages(html) {
  const probe = document.createElement('div')
  probe.setAttribute('aria-hidden', 'true')
  probe.style.cssText = `position:fixed;left:0;top:0;width:${COL_W}px;height:${COL_H}px;visibility:hidden;pointer-events:none;z-index:-1;`
  probe.innerHTML = `<style>${CSS}</style><div class="pdf-doc" style="width:${COL_W}px;height:${COL_H}px">${html}</div>`
  document.body.appendChild(probe)
  try {
    if (document.fonts?.ready) await document.fonts.ready
    await new Promise((r) => requestAnimationFrame(() => r()))
    const doc = probe.querySelector('.pdf-doc')
    const count = Math.min(MAX_PAGES, Math.max(1, Math.ceil((doc.scrollWidth + GAP) / (COL_W + GAP))))
    let runs = []
    try { runs = collectRuns(doc).filter((r) => r.page < count) } catch { runs = [] } // the text layer is a bonus: never block the PDF
    return { count, runs }
  } finally {
    probe.remove()
  }
}

function pageXhtml(index, bodyXhtml) {
  return (
    `<div xmlns="http://www.w3.org/1999/xhtml" style="width:${PX_W}px;height:${PX_H}px;background:#fff;position:relative;overflow:hidden">` +
    `<style>${CSS}</style>` +
    `<div style="position:absolute;left:${MARGIN}px;top:${MARGIN}px;width:${COL_W}px;height:${COL_H}px;overflow:hidden">` +
    `<div class="pdf-doc" style="width:${COL_W}px;height:${COL_H}px;transform:translateX(-${index * (COL_W + GAP)}px)">${bodyXhtml}</div>` +
    `</div></div>`
  )
}

function drawPage(xhtml) {
  return new Promise((resolve, reject) => {
    const svg =
      `<svg xmlns="http://www.w3.org/2000/svg" width="${PX_W * SCALE}" height="${PX_H * SCALE}" viewBox="0 0 ${PX_W} ${PX_H}">` +
      `<foreignObject x="0" y="0" width="${PX_W}" height="${PX_H}">${xhtml}</foreignObject></svg>`
    const img = new Image()
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas')
        canvas.width = PX_W * SCALE
        canvas.height = PX_H * SCALE
        const ctx = canvas.getContext('2d')
        ctx.fillStyle = '#fff'
        ctx.fillRect(0, 0, canvas.width, canvas.height)
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height)
        canvas.toBlob(async (blob) => {
          if (!blob) { reject(new Error('Could not draw the page')); return }
          resolve(new Uint8Array(await blob.arrayBuffer()))
        }, 'image/jpeg', 0.92)
      } catch (err) { reject(err) }
    }
    img.onerror = () => reject(new Error('Could not draw the page'))
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
  })
}

const base64ToBytes = (b64) => {
  const bin = atob(b64)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}
const hex4 = (n) => n.toString(16).padStart(4, '0')
const utf16Hex = (str) => { let h = ''; for (let i = 0; i < str.length; i++) h += hex4(str.charCodeAt(i)); return h }
const num = (n) => (Math.round(n * 100) / 100).toString()

// Registers the invisible font. Every different character gets its own 2-byte code, and a ToUnicode map
// says which character each code stands for, which is what makes copy and search work in any language.
function addTextFont(pdf, runs) {
  const ctx = pdf.context
  const codeOf = new Map()
  for (const r of runs) {
    for (const ch of r.text.replace(/\u00a0/g, ' ')) {
      if (!codeOf.has(ch) && codeOf.size < 65000) codeOf.set(ch, codeOf.size + 1)
    }
  }
  const fontBytes = base64ToBytes(GLYPHLESS_FONT_B64)
  const fontFile = ctx.register(ctx.flateStream(fontBytes, { Length1: fontBytes.length }))
  const descriptor = ctx.register(ctx.obj({
    Type: 'FontDescriptor', FontName: 'GlyphlessText', Flags: 4, FontBBox: [0, -200, 1000, 800],
    ItalicAngle: 0, Ascent: 800, Descent: -200, CapHeight: 800, StemV: 80, FontFile2: fontFile,
  }))
  const cidToGid = ctx.register(ctx.flateStream(new Uint8Array((codeOf.size + 1) * 2))) // every code uses the one empty glyph
  const cidFont = ctx.register(ctx.obj({
    Type: 'Font', Subtype: 'CIDFontType2', BaseFont: 'GlyphlessText',
    CIDSystemInfo: { Registry: PDFString.of('Adobe'), Ordering: PDFString.of('Identity'), Supplement: 0 },
    FontDescriptor: descriptor, DW: 500, CIDToGIDMap: cidToGid,
  }))
  const entries = [...codeOf].map(([ch, code]) => `<${hex4(code)}> <${utf16Hex(ch)}>`)
  let cmap = '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n'
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = entries.slice(i, i + 100)
    cmap += `${chunk.length} beginbfchar\n${chunk.join('\n')}\nendbfchar\n`
  }
  cmap += 'endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n'
  const toUnicode = ctx.register(ctx.flateStream(new TextEncoder().encode(cmap)))
  const font = ctx.register(ctx.obj({
    Type: 'Font', Subtype: 'Type0', BaseFont: 'GlyphlessText', Encoding: 'Identity-H',
    DescendantFonts: [cidFont], ToUnicode: toUnicode,
  }))
  return { font, codeOf }
}

function textLayerOps(runs, codeOf) {
  const lines = []
  for (const r of runs) {
    const chars = [...r.text.replace(/\u00a0/g, ' ')]
    if (!chars.length || r.h < 1 || r.w < 0.5) continue
    const fs = r.h * PT_PER_PX
    const widthPt = r.w * PT_PER_PX
    const tz = Math.max(1, Math.min(2000, (100 * widthPt) / (chars.length * 0.5 * fs)))
    const x = (MARGIN + r.x) * PT_PER_PX
    const y = PT_H - (MARGIN + r.y + r.h * 0.8) * PT_PER_PX // baseline sits about 80% down the line box
    const hex = chars.map((c) => hex4(codeOf.get(c) || 0)).join('')
    lines.push(`BT /GL ${num(fs)} Tf 3 Tr ${num(tz)} Tz 1 0 0 1 ${num(x)} ${num(y)} Tm <${hex}> Tj ET`)
  }
  return lines.join('\n')
}

async function buildPdf(images, title, runs) {
  const pdf = await PDFDocument.create()
  pdf.setTitle(String(title || 'Untitled').slice(0, 200))
  pdf.setProducer('Word Space')
  pdf.setCreator('Word Space')
  const text = runs.length ? addTextFont(pdf, runs) : null
  for (let i = 0; i < images.length; i++) {
    const page = pdf.addPage([PT_W, PT_H])
    const jpg = await pdf.embedJpg(images[i])
    page.drawImage(jpg, { x: 0, y: 0, width: PT_W, height: PT_H })
    if (text) {
      const ops = textLayerOps(runs.filter((r) => r.page === i), text.codeOf)
      if (ops) {
        page.node.setFontDictionary(PDFName.of('GL'), text.font)
        page.node.addContentStream(pdf.context.register(pdf.context.flateStream(new TextEncoder().encode(ops))))
      }
    }
  }
  const bytes = await pdf.save()
  return new Blob([bytes], { type: 'application/pdf' })
}

// html: the entry's content. Returns a Blob of a real PDF file with selectable, searchable text.
export async function htmlToPdf(title, html) {
  const { html: cleanHtml, xhtml } = cleanBody(title || 'Untitled', html)
  const { count, runs } = await layoutPages(cleanHtml)
  const images = []
  for (let i = 0; i < count; i++) images.push(await drawPage(pageXhtml(i, xhtml)))
  return buildPdf(images, title, runs)
}

export async function blobToBase64(blob) {
  const bytes = new Uint8Array(await blob.arrayBuffer())
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000))
  return btoa(bin)
}
