// Auto-pagination: when text runs past the bottom of a page it flows onto the next one,
// and when text is deleted, text from the next page flows back up (like Word).
// Works directly on the pages' editable boxes; App.jsx keeps the saved copy in step.

const BLOCK = /^(P|DIV|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|PRE|HR|FIGURE|SECTION|ARTICLE)$/
const isBlock = (n) => n.nodeType === 1 && BLOCK.test(n.tagName)
const isList = (n) => n.nodeType === 1 && (n.tagName === 'UL' || n.tagName === 'OL')
const isMark = (n) => n.nodeType === 1 && n.hasAttribute('data-pg-mark')
const blank = (n) => n.nodeType === 3 && !n.nodeValue.trim()
const ATOMIC = /^(TABLE|HR|FIGURE)$/

// ---- the caret travels with its text: drop a tiny marker at it, move things, then put the caret back ----
function markSelection(els) {
  const sel = window.getSelection()
  if (!sel || !sel.rangeCount) return
  const range = sel.getRangeAt(0)
  const inside = (node) => els.some(el => el && el.contains(node))
  if (!inside(range.startContainer) || !inside(range.endContainer)) return
  const mk = (k) => { const s = document.createElement('span'); s.setAttribute('data-pg-mark', k); return s }
  if (range.collapsed) range.insertNode(mk('a'))
  else {
    const end = range.cloneRange(); end.collapse(false); end.insertNode(mk('e'))
    const start = range.cloneRange(); start.collapse(true); start.insertNode(mk('a'))
  }
}

/** Puts the caret back where its marker is; returns the index of the page it ended up on (or -1). */
export function restoreCaret(els) {
  const find = (k) => els.map(el => el?.querySelector(`[data-pg-mark="${k}"]`)).find(Boolean)
  const a = find('a')
  const e = find('e')
  els.forEach(el => el?.querySelectorAll('[data-pg-mark]').forEach(m => { if (m !== a && m !== e) m.remove() }))
  if (!a) return -1
  const range = document.createRange()
  if (e) { range.setStartAfter(a); range.setEndBefore(e) } else { range.setStartBefore(a); range.collapse(true) }
  const index = els.findIndex(el => el && el.contains(a))
  const hosts = [a.parentNode, e?.parentNode]
  a.remove()
  e?.remove()
  hosts.forEach(h => h?.normalize?.())
  els[index]?.focus({ preventScroll: true })
  const sel = window.getSelection()
  sel.removeAllRanges()
  sel.addRange(range)
  const at = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement
  at?.scrollIntoView?.({ block: 'nearest' })
  return index
}

// ---- measuring ----
function geo(el, ratio) {
  const page = el.closest('.canvas-page')
  const pr = page.getBoundingClientRect()
  const z = pr.width / (page.offsetWidth || 1) // the editor can be zoomed; rects are in screen pixels, CSS lengths aren't
  const cs = getComputedStyle(page)
  const pad = (parseFloat(cs.paddingBottom) + parseFloat(cs.borderBottomWidth)) * z
  const limit = pr.top + pr.width * ratio - pad // text must end above this line
  const lastEl = el.lastElementChild
  const bottom = lastEl ? lastEl.getBoundingClientRect().bottom : el.getBoundingClientRect().top
  return { over: bottom > limit + 1.5, limit }
}

function lineHeightOf(node) {
  const w = document.createTreeWalker(node, NodeFilter.SHOW_TEXT)
  for (let t = w.nextNode(); t; t = w.nextNode()) {
    if (!t.nodeValue.trim()) continue
    const r = document.createRange()
    r.selectNodeContents(t)
    const rect = r.getClientRects()[0]
    if (rect) return rect.height
  }
  return 20
}

// ---- moving things ----
function wrapStray(el) {
  while (el.lastChild && blank(el.lastChild)) el.lastChild.remove()
  let run = []
  const flush = () => {
    if (!run.length) return
    const div = document.createElement('div')
    el.insertBefore(div, run[0])
    run.forEach(n => div.appendChild(n))
    run = []
  }
  Array.from(el.childNodes).forEach((n) => {
    if (isBlock(n) || blank(n)) flush()
    else run.push(n)
  })
  flush()
}

// put a block at the start of the next page, joining the list that carried over if it is the same kind
function prepend(target, node) {
  const first = target.firstChild
  if (isList(node) && first && first.nodeType === 1 && first.tagName === node.tagName && first.hasAttribute('data-cont')) {
    while (node.lastChild) first.insertBefore(node.lastChild, first.firstChild)
    if (node.tagName === 'OL') { if (node.getAttribute('start')) first.setAttribute('start', node.getAttribute('start')); else first.removeAttribute('start') }
    node.remove()
    return
  }
  target.insertBefore(node, first)
}

// the copy of a list (or wrapper) at the start of the next page that its overflow goes into
function carryFor(container, target) {
  let carry = target.firstChild
  if (!(carry && carry.nodeType === 1 && carry.tagName === container.tagName && carry.hasAttribute('data-cont'))) {
    carry = container.cloneNode(false)
    carry.removeAttribute('id')
    carry.setAttribute('data-cont', '1')
    target.insertBefore(carry, target.firstChild)
  }
  return carry
}

// move the last item of a list (or the last block of a wrapper) onto the next page
function moveLastChild(container, target) {
  const child = container.lastElementChild
  const carry = carryFor(container, target)
  carry.insertBefore(child, carry.firstChild)
  if (carry.tagName === 'OL') carry.setAttribute('start', String((parseInt(container.getAttribute('start'), 10) || 1) + container.children.length))
}

// cut a paragraph where it crosses the limit; returns the part that goes to the next page
function splitText(block, limit) {
  const r = document.createRange()
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
  let node = null
  let before = false
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!n.nodeValue) continue
    r.selectNodeContents(n)
    const rects = r.getClientRects()
    if (rects.length && rects[rects.length - 1].bottom > limit + 0.5) { node = n; break }
    if (n.nodeValue.trim()) before = true
  }
  if (!node) return null
  const bottomOf = (k) => {
    r.setStart(node, k)
    r.setEnd(node, k + 1)
    const rs = r.getClientRects()
    return rs.length ? rs[rs.length - 1].bottom : null
  }
  let lo = 0
  let hi = node.nodeValue.length - 1
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    const b = bottomOf(mid)
    if (b !== null && b > limit + 0.5) hi = mid
    else lo = mid + 1
  }
  let k = lo
  let s = k
  while (s > 0 && !/\s/.test(node.nodeValue[s - 1])) s-- // break between words
  if (s > 0 || before) k = s
  if (k === 0 && !before) return null
  const range = document.createRange()
  range.setStart(node, k)
  range.setEnd(block, block.childNodes.length)
  const frag = range.extractContents()
  // inline wrappers left empty behind the cut
  for (let c = block.lastChild; c && c.nodeType === 1 && !c.textContent && !c.querySelector('img, br') && !isMark(c); c = block.lastChild) c.remove()
  const tail = block.cloneNode(false)
  tail.removeAttribute('id')
  tail.appendChild(frag)
  tail.setAttribute('data-cont', '1')
  block.setAttribute('data-head', '1')
  return tail
}

// push the last thing on a page onto the next; false when nothing more can be moved
function pushOverflow(el, target, limit) {
  wrapStray(el)
  const last = el.lastChild
  if (!last || last.nodeType !== 1) return false
  const only = !last.previousElementSibling
  const top = last.getBoundingClientRect().top
  const room = top < limit - lineHeightOf(last) * 1.2 // is there space for at least a line before the limit?
  const container = isList(last) || (!ATOMIC.test(last.tagName) && Array.from(last.children).some(isBlock))
  if (container) {
    if (last.children.length > 1) { moveLastChild(last, target); return true }
    if (!isList(last)) { // a wrapper around a single block: work on what is inside it
      const carry = carryFor(last, target)
      const moved = pushOverflow(last, carry, limit)
      if (!moved && !carry.firstChild) carry.remove()
      if (moved) return true
    }
    if (only) return false
  } else if (!ATOMIC.test(last.tagName) && room) {
    const tail = splitText(last, limit)
    if (tail) { prepend(target, tail); return true }
  }
  if (only) return false
  prepend(target, last)
  return true
}

// bring the first block of the next page up if there is room for all of it
function pullFirst(cur, nxt, limit) {
  while (nxt.firstChild && (blank(nxt.firstChild))) nxt.firstChild.remove()
  const first = nxt.firstElementChild
  if (!first || nxt.firstChild !== first || !cur.childNodes.length) return false
  wrapStray(cur)
  const lastEl = cur.lastElementChild
  const free = limit - (lastEl ? lastEl.getBoundingClientRect().bottom : cur.getBoundingClientRect().top)
  const second = first.nextElementSibling
  const rect = first.getBoundingClientRect()
  const gap = second ? Math.max(0, second.getBoundingClientRect().top - rect.bottom) : 0
  const slack = 2
  const fits = (h) => h + gap + slack <= free

  if (first.hasAttribute('data-cont') && lastEl && lastEl.tagName === first.tagName) {
    if (isList(first) || Array.from(first.children).some(isBlock)) { // carried-over list: bring items back one at a time
      const item = first.firstElementChild
      if (!item || !fits(item.getBoundingClientRect().height)) return false
      lastEl.appendChild(item)
      if (!first.firstElementChild) first.remove()
      return true
    }
    if (!lastEl.hasAttribute('data-head') || cur.querySelectorAll('[data-head]').length !== 1) return false
    const whole = fits(rect.height)
    if (!whole && !canPartial(first, free)) return false
    while (first.firstChild) lastEl.appendChild(first.firstChild) // the paragraph is whole again...
    first.remove()
    if (whole) { lastEl.removeAttribute('data-head'); return true }
    const tail = splitText(lastEl, limit) // ...then cut again where the page ends, so as many lines as fit come up
    if (tail) prepend(nxt, tail)
    return true
  }
  if (fits(rect.height)) { cur.appendChild(first); return true }
  if (!canPartial(first, free)) return false
  cur.appendChild(first)
  const tail = splitText(first, limit)
  if (tail) { prepend(nxt, tail); return true }
  nxt.insertBefore(first, nxt.firstChild) // couldn't be cut: leave it where it was
  return false
}

// a paragraph can come up a few lines at a time once there is room for at least one line
function canPartial(block, free) {
  return !isList(block) && !ATOMIC.test(block.tagName) && !Array.from(block.children).some(isBlock) && free >= lineHeightOf(block) * 1.05 + 2
}

const isEmpty = (el) => !el.querySelector('*') && !el.textContent.trim()

/**
 * @param {HTMLElement[]} els  the editable boxes, one per page, in order
 * @param {{landscape?: boolean, shrink?: boolean, a4?: boolean}} [opts]
 * @returns {{changed: boolean, created: string|null, removed: number[]}}
 *   created: HTML for a new last page (the caller adds it), removed: indices of pages that were emptied
 */
export function paginateDom(els, { landscape = false, shrink = false, a4 = false } = {}) {
  const out = { changed: false, created: null, removed: [] }
  if (!els.length || els.some(e => !e || !e.closest('.canvas-page'))) return out
  // Letter pages normally; A4 (Samsung Notes-style pages) in the phone's Page layout
  const tall = a4 ? 297 / 210 : 11 / 8.5
  const ratio = landscape ? 1 / tall : tall
  markSelection(els)

  const flow = (pages) => {
    for (let i = 0; i < pages.length; i++) {
      let g = geo(pages[i], ratio)
      if (!g.over) continue
      const last = i === pages.length - 1
      const target = last ? document.createElement('div') : pages[i + 1]
      for (let guard = 0; g.over && guard < 1500; guard++) {
        if (!pushOverflow(pages[i], target, g.limit)) break
        out.changed = true
        g = geo(pages[i], ratio)
      }
      if (last && target.childNodes.length) out.created = target.innerHTML
    }
  }
  flow(els)

  if (shrink) {
    const list = els.map((el, idx) => ({ el, idx }))
    for (let i = 0, guard = 0; i < list.length - 1 && guard < 3000; guard++) {
      const cur = list[i].el
      const nxt = list[i + 1].el
      if (!pullFirst(cur, nxt, geo(cur, ratio).limit)) { i++; continue }
      out.changed = true
      if (isEmpty(nxt)) { out.removed.push(list[i + 1].idx); list.splice(i + 1, 1) }
    }
    if (out.changed) flow(list.map(x => x.el)) // anything that came up too far goes straight back down
  }
  return out
}
