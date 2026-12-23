import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent, MouseEvent, PointerEvent as ReactPointerEvent } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import {
  Bookmark as BookmarkIcon,
  BookmarkPlus,
  CopyPlus,
  Download,
  ExternalLink,
  File,
  FilePlus2,
  MoreHorizontal,
  PanelLeftClose,
  Pencil,
  RotateCcw,
  RotateCw,
  ScanText,
  Search,
  Trash2,
  X,
} from 'lucide-react'
import type { ActiveSearchMatch, Bookmark, SearchResult } from '../types'
import { bookmarkTargetLabel, type BookmarkMove } from '../lib/bookmarks'
import { emptyCanvas, holdPage } from '../lib/pageMemory'
import { getPageTextContent } from '../lib/pdf'
import { pageIndicesForTransfer } from '../lib/pageTransfer'
import { normalizeSearchValue } from '../lib/search'
import { createDocumentSearch } from '../lib/documentSearch'
import { cx, errorMessage } from '../lib/utils'
import { EmptyState, IconButton } from './ui'

type SidebarTab = 'pages' | 'bookmarks' | 'search'

const THUMBNAIL_ROW_HEIGHT = 222
const THUMBNAIL_OVERSCAN = 2
const BOOKMARK_DRAG_TYPE = 'application/x-simple-pdf-bookmark'

// Pages the search index read without any text: scans that may need recognising.
const pagesWithoutText = new WeakMap<PDFDocumentProxy, Set<number>>()

const searchDocument = createDocumentSearch<PDFDocumentProxy>(async (pdf, pageIndex, isCancelled) => {
  if (isCancelled()) return null
  const page = await pdf.getPage(pageIndex + 1)
  if (isCancelled()) return null
  const content = await getPageTextContent(page)
  if (isCancelled()) return null
  const text = content.items.map((item) => ('str' in item ? item.str : '')).join(' ')
  let empty = pagesWithoutText.get(pdf)
  if (!empty) pagesWithoutText.set(pdf, empty = new Set())
  if (text.trim()) empty.delete(pageIndex)
  else empty.add(pageIndex)
  return text
})

interface SearchOccurrence {
  resultIndex: number
  pageIndex: number
  occurrenceIndex: number
}

function flattenSearchResults(results: SearchResult[]): SearchOccurrence[] {
  return results.flatMap((result, resultIndex) => (
    Array.from({ length: result.count }, (_, occurrenceIndex) => ({
      resultIndex,
      pageIndex: result.pageIndex,
      occurrenceIndex,
    }))
  ))
}

function findLastOccurrenceAtOrBefore(occurrences: SearchOccurrence[], pageIndex: number) {
  for (let index = occurrences.length - 1; index >= 0; index -= 1) {
    if (occurrences[index].pageIndex <= pageIndex) return index
  }
  return -1
}

interface PageThumbnailProps {
  pdf: PDFDocumentProxy
  index: number
  selected: boolean
  current: boolean
  bookmarked: boolean
  rotation: number
  canDelete: boolean
  exportPageCount: number
  onClick: (event: MouseEvent) => void
  onPress: (event: ReactPointerEvent<HTMLDivElement>) => void
  onRotateLeft: () => void
  onRotateRight: () => void
  onDelete: () => void
}

/** What a thumbnail's rotate button will turn: the whole selection when there is one, else that page. */
function rotateLabel(index: number, selectedCount: number, direction: 'left' | 'right') {
  return selectedCount > 1 ? `Rotate ${selectedCount} selected pages ${direction}` : `Rotate page ${index + 1} ${direction}`
}

function PageThumbnail({
  pdf, index, selected, current, bookmarked, rotation, canDelete, exportPageCount, onClick,
  onPress, onRotateLeft, onRotateRight, onDelete,
}: PageThumbnailProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null)
  const attachCanvas = useCallback((canvas: HTMLCanvasElement | null) => {
    if (!canvas) emptyCanvas(canvasRef.current)
    canvasRef.current = canvas
  }, [])
  const paperRef = useRef<HTMLDivElement>(null)
  const [error, setError] = useState(false)

  useEffect(() => {
    let cancelled = false
    let renderTask: { cancel: () => void; promise: Promise<void> } | null = null
    let renderTimer = 0
    let release: (() => void) | null = null
    setError(false)
    if (canvasRef.current) {
      canvasRef.current.width = 1
      canvasRef.current.height = 1
      // An empty opaque canvas would show as a black page.
      canvasRef.current.style.visibility = 'hidden'
    }
    async function render() {
      try {
        const page = await pdf.getPage(index + 1)
        if (cancelled || !canvasRef.current) return
        const pageRotation = (((page.rotate || 0) + rotation) % 360 + 360) % 360
        const base = page.getViewport({ scale: 1, rotation: pageRotation })
        const scale = Math.min(168 / base.width, 168 / base.height)
        const viewport = page.getViewport({ scale, rotation: pageRotation })
        const dpr = Math.min(window.devicePixelRatio || 1, 2)
        const canvas = canvasRef.current
        canvas.width = Math.floor(viewport.width * dpr)
        canvas.height = Math.floor(viewport.height * dpr)
        canvas.style.width = `${viewport.width}px`
        canvas.style.height = `${viewport.height}px`
        if (paperRef.current) {
          paperRef.current.style.width = `${viewport.width}px`
          paperRef.current.style.height = `${viewport.height}px`
        }
        const context = canvas.getContext('2d', { alpha: false })
        if (!context) return
        // An opaque canvas is black until the page is drawn.
        context.fillStyle = '#fff'
        context.fillRect(0, 0, canvas.width, canvas.height)
        canvas.style.visibility = ''
        release = holdPage(pdf, index)
        renderTask = page.render({
          canvasContext: context,
          viewport,
          transform: dpr === 1 ? undefined : [dpr, 0, 0, dpr, 0, 0],
        })
        await renderTask.promise
      } catch (renderError) {
        if (!cancelled && (renderError as Error)?.name !== 'RenderingCancelledException') setError(true)
      } finally {
        release?.()
      }
    }
    // Give the full-size page first access to pdf.js' worker during document open.
    renderTimer = window.setTimeout(render, 300)
    return () => {
      cancelled = true
      window.clearTimeout(renderTimer)
      renderTask?.cancel()
    }
  }, [pdf, index, rotation])

  return (
    <div
      className={cx('thumbnail-item', selected && 'is-selected', current && 'is-current')}
      role="option"
      aria-selected={selected}
      tabIndex={current ? 0 : -1}
      data-page-index={index}
      title={exportPageCount > 1 ? `Drag to move ${exportPageCount} pages, or out of the window to save them as a PDF` : 'Drag to move, or out of the window to save as a PDF'}
      onPointerDown={(event) => { if (!(event.target as Element).closest('button')) onPress(event) }}
      onClick={onClick}
    >
      <div className="thumbnail-paper" ref={paperRef}>
        {error ? <span className="thumbnail-error">Preview unavailable</span> : <canvas ref={attachCanvas} />}
        {bookmarked && <span className="thumbnail-bookmark" title="Bookmarked"><BookmarkIcon size={11} fill="currentColor" /></span>}
        {selected && (
          <div className="thumbnail-actions" role="group" aria-label={`Actions for page ${index + 1}`}>
            <button
              type="button"
              title={rotateLabel(index, exportPageCount, 'left')}
              aria-label={rotateLabel(index, exportPageCount, 'left')}
              onPointerDown={(event) => event.stopPropagation()}
              onClick={(event) => { event.stopPropagation(); onRotateLeft() }}
            ><RotateCcw size={13} strokeWidth={1.9} /></button>
            <button
              type="button"
              title={rotateLabel(index, exportPageCount, 'right')}
              aria-label={rotateLabel(index, exportPageCount, 'right')}
              onPointerDown={(event) => event.stopPropagation()}
              onClick={(event) => { event.stopPropagation(); onRotateRight() }}
            ><RotateCw size={13} strokeWidth={1.9} /></button>
            <button
              type="button"
              className="thumbnail-delete"
              title={canDelete ? 'Delete page' : 'A PDF must keep one page'}
              aria-label={`Delete page ${index + 1}`}
              disabled={!canDelete}
              onPointerDown={(event) => event.stopPropagation()}
              onClick={(event) => { event.stopPropagation(); onDelete() }}
            ><Trash2 size={13} strokeWidth={1.9} /></button>
          </div>
        )}
      </div>
      <div className="thumbnail-meta">
        <span>{index + 1}</span>
        {current && <small>Current</small>}
      </div>
    </div>
  )
}

interface SidebarProps {
  pdf: PDFDocumentProxy
  pageIndex: number
  selectedPages: Set<number>
  pageRotations: Record<number, number>
  bookmarks: Bookmark[]
  searchRequestId: number
  onActiveSearchMatch: (match: ActiveSearchMatch | null) => void
  onClose: () => void
  onPage: (index: number) => void
  onSelectPage: (index: number, event: MouseEvent) => void
  onInsertBlank: () => void
  onAddPages: () => void
  onDuplicatePages: () => void
  /** The pages to turn: the selection when the clicked page is part of it, else that page alone. */
  onRotateLeft: (indices: number[]) => void
  onRotateRight: (indices: number[]) => void
  onDeletePages: () => void
  onPagePress: (index: number, event: ReactPointerEvent<HTMLElement>) => void
  onExportPages: () => void
  /** False when the outline could not be read (or the PDF is read-only): no rename or delete. */
  bookmarksEditable: boolean
  /** Go to the bookmark's page, or open its web link. */
  onOpenBookmark: (bookmark: Bookmark) => void
  onDeleteBookmark: (id: string) => void
  onRenameBookmark: (id: string, label: string) => void
  /** Adds a bookmark for the current page and returns it, or null when that is not possible. */
  onAddBookmark: () => Bookmark | null
  onMoveBookmark: (id: string, move: BookmarkMove) => void
  onDropBookmark: (id: string, targetId: string, where: 'before' | 'after' | 'inside') => void
  /** Opens Recognize text for the pages that need it. */
  onRecognizeText?: () => void
}

export function Sidebar({
  pdf, pageIndex, selectedPages, pageRotations, bookmarks, searchRequestId, onClose, onPage, onSelectPage,
  onInsertBlank, onAddPages, onDuplicatePages, onRotateLeft, onRotateRight,
  onDeletePages, onPagePress, onExportPages,
  bookmarksEditable, onOpenBookmark, onDeleteBookmark, onRenameBookmark, onAddBookmark, onMoveBookmark, onDropBookmark, onActiveSearchMatch, onRecognizeText,
}: SidebarProps) {
  const [tab, setTab] = useState<SidebarTab>('pages')
  // Bookmark being renamed in place (Electron has no window.prompt).
  const [renamingBookmarkId, setRenamingBookmarkId] = useState<string | null>(null)
  const [renameDraft, setRenameDraft] = useState('')
  const renamingBookmarkRef = useRef<string | null>(null)
  const draggedBookmarkRef = useRef<string | null>(null)
  const [bookmarkDrop, setBookmarkDrop] = useState<{ id: string; where: 'before' | 'after' | 'inside' } | null>(null)
  const [query, setQuery] = useState('')
  const [searching, setSearching] = useState(false)
  const [searchError, setSearchError] = useState('')
  const [results, setResults] = useState<SearchResult[]>([])
  const [lastSearchedQuery, setLastSearchedQuery] = useState('')
  const [activeMatchIndex, setActiveMatchIndex] = useState(-1)
  const [textlessPages, setTextlessPages] = useState(0)
  const [pageMenuOpen, setPageMenuOpen] = useState(false)
  const pageMenuRef = useRef<HTMLDivElement>(null)
  const currentRef = useRef<HTMLDivElement>(null)
  const searchInputRef = useRef<HTMLInputElement>(null)
  const lastNonSearchTab = useRef<Exclude<SidebarTab, 'search'>>('pages')
  const searchRunRef = useRef(0)
  const [thumbnailWindow, setThumbnailWindow] = useState(() => ({
    start: 0,
    end: Math.min(pdf.numPages, 8),
  }))
  const visibleThumbnailRows = useMemo(() => (
    Array.from({ length: Math.max(0, thumbnailWindow.end - thumbnailWindow.start) }, (_, offset) => thumbnailWindow.start + offset)
  ), [thumbnailWindow])
  const searchOccurrences = useMemo(() => flattenSearchResults(results), [results])
  const activeResultIndex = searchOccurrences[activeMatchIndex]?.resultIndex ?? -1

  const updateThumbnailWindow = useCallback((element: HTMLDivElement) => {
    const visibleStart = Math.floor(element.scrollTop / THUMBNAIL_ROW_HEIGHT)
    const visibleEnd = Math.ceil((element.scrollTop + element.clientHeight) / THUMBNAIL_ROW_HEIGHT)
    const next = {
      start: Math.min(pdf.numPages, Math.max(0, visibleStart - THUMBNAIL_OVERSCAN)),
      end: Math.min(pdf.numPages, visibleEnd + THUMBNAIL_OVERSCAN),
    }
    setThumbnailWindow((current) => current.start === next.start && current.end === next.end ? current : next)
  }, [pdf.numPages])

  useEffect(() => {
    if (tab !== 'pages' || !currentRef.current) return
    const element = currentRef.current
    const targetTop = pageIndex * THUMBNAIL_ROW_HEIGHT
    const targetBottom = targetTop + THUMBNAIL_ROW_HEIGHT
    if (targetTop < element.scrollTop) element.scrollTop = targetTop
    else if (targetBottom > element.scrollTop + element.clientHeight) element.scrollTop = targetBottom - element.clientHeight
    updateThumbnailWindow(element)
  }, [pageIndex, tab, updateThumbnailWindow])

  useEffect(() => {
    if (tab !== 'pages' || !currentRef.current) return
    const element = currentRef.current
    updateThumbnailWindow(element)
    if (typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(() => updateThumbnailWindow(element))
    observer.observe(element)
    return () => observer.disconnect()
  }, [tab, updateThumbnailWindow])

  useEffect(() => {
    searchRunRef.current += 1
    setQuery('')
    setResults([])
    setLastSearchedQuery('')
    setActiveMatchIndex(-1)
    setTextlessPages(0)
    onActiveSearchMatch(null)
    setSearchError('')
    setSearching(false)
    return () => { searchRunRef.current += 1 }
  }, [pdf, onActiveSearchMatch])

  useEffect(() => {
    if (searchRequestId <= 0) return
    if (tab !== 'search') {
      lastNonSearchTab.current = tab
      setTab('search')
    }
    const focusSearch = () => {
      searchInputRef.current?.focus()
      searchInputRef.current?.select()
    }
    const frame = window.requestAnimationFrame(focusSearch)
    const timer = window.setTimeout(focusSearch, 0)
    return () => {
      window.cancelAnimationFrame(frame)
      window.clearTimeout(timer)
    }
  }, [searchRequestId])

  useEffect(() => {
    if (tab === 'search') searchInputRef.current?.focus()
  }, [tab])

  // The page actions menu closes on a click elsewhere and on Escape, like the toolbar's More menu.
  useEffect(() => {
    if (!pageMenuOpen) return
    const close = (event: PointerEvent) => { if (!pageMenuRef.current?.contains(event.target as Node)) setPageMenuOpen(false) }
    // Closing the menu is all this Escape does (it must not also leave the active tool).
    const escape = (event: KeyboardEvent) => { if (event.key === 'Escape') { event.preventDefault(); setPageMenuOpen(false) } }
    // pointerdown, in capture: the Hand tool cancels the mousedown that would follow.
    window.addEventListener('pointerdown', close, true)
    window.addEventListener('keydown', escape, true)
    return () => {
      window.removeEventListener('pointerdown', close, true)
      window.removeEventListener('keydown', escape, true)
    }
  }, [pageMenuOpen])

  useEffect(() => {
    if (tab !== 'search' || activeResultIndex < 0) return
    document.querySelector<HTMLElement>(`[data-search-result="${activeResultIndex}"]`)?.scrollIntoView({ block: 'nearest' })
  }, [tab, activeResultIndex])

  function activateOccurrence(
    nextIndex: number,
    occurrences = searchOccurrences,
    needle = lastSearchedQuery,
  ) {
    const occurrence = occurrences[nextIndex]
    if (!occurrence || !needle) return
    setActiveMatchIndex(nextIndex)
    onActiveSearchMatch({
      pageIndex: occurrence.pageIndex,
      occurrenceIndex: occurrence.occurrenceIndex,
      query: needle,
    })
    onPage(occurrence.pageIndex)
  }

  function navigateResults(direction: 1 | -1) {
    if (!searchOccurrences.length) return
    let nextIndex: number
    if (activeMatchIndex >= 0) {
      nextIndex = (activeMatchIndex + direction + searchOccurrences.length) % searchOccurrences.length
    } else if (direction === 1) {
      const afterCurrent = searchOccurrences.findIndex((result) => result.pageIndex >= pageIndex)
      nextIndex = afterCurrent >= 0 ? afterCurrent : 0
    } else {
      const beforeCurrent = findLastOccurrenceAtOrBefore(searchOccurrences, pageIndex)
      nextIndex = beforeCurrent >= 0 ? beforeCurrent : searchOccurrences.length - 1
    }
    activateOccurrence(nextIndex)
  }

  async function runSearch(direction: 1 | -1 = 1) {
    const runId = ++searchRunRef.current
    const needle = normalizeSearchValue(query)
    if (!needle) {
      setResults([])
      setLastSearchedQuery('')
      setActiveMatchIndex(-1)
      onActiveSearchMatch(null)
      setSearching(false)
      setSearchError('')
      return
    }
    setSearching(true)
    setSearchError('')
    try {
      const matches = await searchDocument(pdf, needle, { isCancelled: () => runId !== searchRunRef.current })
      if (!matches || runId !== searchRunRef.current) return
      setResults(matches)
      setLastSearchedQuery(needle)
      // Every page has been read by now.
      setTextlessPages(pagesWithoutText.get(pdf)?.size ?? 0)
      if (matches.length) {
        const occurrences = flattenSearchResults(matches)
        let nextIndex: number
        if (direction === 1) {
          const afterCurrent = occurrences.findIndex((result) => result.pageIndex >= pageIndex)
          nextIndex = afterCurrent >= 0 ? afterCurrent : 0
        } else {
          const beforeCurrent = findLastOccurrenceAtOrBefore(occurrences, pageIndex)
          nextIndex = beforeCurrent >= 0 ? beforeCurrent : occurrences.length - 1
        }
        activateOccurrence(nextIndex, occurrences, needle)
      } else {
        setActiveMatchIndex(-1)
        onActiveSearchMatch(null)
      }
    } catch (error) {
      if (runId === searchRunRef.current) setSearchError(errorMessage(error))
    } finally {
      if (runId === searchRunRef.current) setSearching(false)
    }
  }

  function openSearch() {
    if (tab !== 'search') lastNonSearchTab.current = tab
    setTab('search')
  }

  function dismissSearch() {
    searchRunRef.current += 1
    setSearching(false)
    onActiveSearchMatch(null)
    setTab(lastNonSearchTab.current)
    window.requestAnimationFrame(() => {
      document.querySelector<HTMLButtonElement>('.sidebar-tabs button[aria-selected="true"]')?.focus()
    })
  }

  function handleSearchKeyDown(event: ReactKeyboardEvent<HTMLInputElement>) {
    if (event.key === 'Escape') {
      // Fullscreen Escape remains owned by App so immersive mode always exits.
      if (document.fullscreenElement) return
      event.preventDefault()
      event.stopPropagation()
      dismissSearch()
      return
    }
    if (event.key !== 'Enter') return
    event.preventDefault()
    const direction: 1 | -1 = event.shiftKey ? -1 : 1
    if (!searching && results.length && normalizeSearchValue(query) === lastSearchedQuery) navigateResults(direction)
    else void runSearch(direction)
  }

  function startRename(bookmark: Bookmark) {
    if (!bookmarksEditable) return
    renamingBookmarkRef.current = bookmark.id
    setRenameDraft(bookmark.label)
    setRenamingBookmarkId(bookmark.id)
  }

  // Enter or leaving the field keeps the new name; Escape keeps the old one.
  // Runs once per rename even though removing the field can also blur it.
  function finishRename(keep: boolean) {
    const id = renamingBookmarkRef.current
    if (!id) return
    renamingBookmarkRef.current = null
    setRenamingBookmarkId(null)
    if (keep) onRenameBookmark(id, renameDraft)
    // Return focus to the row, unless something else has taken it since.
    window.setTimeout(() => {
      const active = document.activeElement
      if (active && active !== document.body) return
      document.querySelector<HTMLElement>(`[data-bookmark-id="${CSS.escape(id)}"] .bookmark-main`)?.focus({ preventScroll: true })
    }, 0)
  }

  return (
    <aside className="sidebar">
      <div className="sidebar-header">
        <div className="sidebar-tabs" role="tablist">
          <button type="button" role="tab" aria-selected={tab === 'pages'} onClick={() => { onActiveSearchMatch(null); setTab('pages') }}>Pages</button>
          <button type="button" role="tab" aria-selected={tab === 'bookmarks'} onClick={() => { onActiveSearchMatch(null); setTab('bookmarks') }}>Bookmarks</button>
          <button type="button" className="tab-icon" role="tab" aria-label="Search" aria-selected={tab === 'search'} onClick={openSearch}><Search size={15} /></button>
        </div>
        <IconButton icon={PanelLeftClose} label="Close sidebar" compact onClick={onClose} />
      </div>

      {tab === 'pages' && (
        <>
          <div className="sidebar-summary">
            <span>{pdf.numPages} {pdf.numPages === 1 ? 'page' : 'pages'}</span>
            {selectedPages.size > 1 && <strong>{selectedPages.size} selected</strong>}
          </div>
          <div
            className="thumbnails"
            ref={currentRef}
            role="listbox"
            aria-label="PDF pages"
            aria-multiselectable="true"
            onScroll={(event) => updateThumbnailWindow(event.currentTarget)}
          >
            <div className="thumbnail-virtual-spacer" style={{ height: pdf.numPages * THUMBNAIL_ROW_HEIGHT }}>
              {visibleThumbnailRows.map((index) => (
                <div key={index} className="thumbnail-virtual-row" style={{ transform: `translateY(${index * THUMBNAIL_ROW_HEIGHT}px)` }}>
                  <PageThumbnail
                    pdf={pdf}
                    index={index}
                    selected={selectedPages.has(index)}
                    current={pageIndex === index}
                    bookmarked={bookmarks.some((bookmark) => bookmark.pageIndex === index)}
                    rotation={pageRotations[index] || 0}
                    canDelete={selectedPages.size < pdf.numPages}
                    exportPageCount={selectedPages.has(index) ? selectedPages.size : 1}
                    onClick={(event) => onSelectPage(index, event)}
                    // The clicked page's own selection, as for dragging: a page
                    // outside the selection is turned alone.
                    onRotateLeft={() => onRotateLeft(pageIndicesForTransfer(selectedPages, index))}
                    onRotateRight={() => onRotateRight(pageIndicesForTransfer(selectedPages, index))}
                    onDelete={onDeletePages}
                    onPress={(event) => onPagePress(index, event)}
                  />
                </div>
              ))}
            </div>
          </div>
          <div className="sidebar-footer">
            <div className="page-action-menu" ref={pageMenuRef}>
              <IconButton icon={MoreHorizontal} label="More page actions" active={pageMenuOpen} onClick={() => setPageMenuOpen((open) => !open)} />
              {pageMenuOpen && (
                <div className="page-actions-popover" role="menu">
                  <button type="button" role="menuitem" aria-label="Export selected pages" onClick={() => { setPageMenuOpen(false); onExportPages() }}><Download size={15} /><span><strong>Export selected</strong><small>Save the selection as one PDF</small></span></button>
                  <button type="button" role="menuitem" aria-label="Add pages from files" onClick={() => { setPageMenuOpen(false); onAddPages() }}><FilePlus2 size={15} /><span><strong>Add pages from files</strong><small>Insert after the current page</small></span></button>
                  <button type="button" role="menuitem" onClick={() => { setPageMenuOpen(false); onDuplicatePages() }}><CopyPlus size={15} /><span><strong>Duplicate selected</strong><small>Create a copy after each page</small></span></button>
                  <button type="button" role="menuitem" onClick={() => { setPageMenuOpen(false); onInsertBlank() }}><File size={15} /><span><strong>Insert blank page</strong><small>Add after the current page</small></span></button>
                </div>
              )}
            </div>
          </div>
        </>
      )}

      {tab === 'bookmarks' && (
        <div className="sidebar-pane">
          {bookmarksEditable && (
            <button
              type="button"
              className="ui-button ghost sm bookmark-add"
              onClick={() => { const added = onAddBookmark(); if (added) startRename(added) }}
            ><BookmarkPlus strokeWidth={1.8} aria-hidden="true" /><span>Add bookmark for page {pageIndex + 1}</span></button>
          )}
          {bookmarks.length ? (
            <div className="bookmark-list">
              {bookmarks
                .map((bookmark) => {
                  const renaming = renamingBookmarkId === bookmark.id
                  const titleStyle = { fontWeight: bookmark.bold ? 700 : undefined, fontStyle: bookmark.italic ? 'italic' as const : undefined }
                  return (
                    <div
                      key={bookmark.id}
                      data-bookmark-id={bookmark.id}
                      className={cx('bookmark-row', bookmark.pageIndex === pageIndex && 'is-current')}
                      style={{ paddingLeft: Math.min(6, bookmark.depth || 0) * 13 }}
                      data-drop={bookmarkDrop?.id === bookmark.id ? bookmarkDrop.where : undefined}
                      draggable={bookmarksEditable && !renaming}
                      onDragStart={(event) => {
                        draggedBookmarkRef.current = bookmark.id
                        event.dataTransfer.effectAllowed = 'move'
                        event.dataTransfer.setData(BOOKMARK_DRAG_TYPE, bookmark.id)
                      }}
                      onDragOver={(event) => {
                        if (!draggedBookmarkRef.current || !Array.from(event.dataTransfer.types).includes(BOOKMARK_DRAG_TYPE)) return
                        event.preventDefault()
                        event.dataTransfer.dropEffect = 'move'
                        const bounds = event.currentTarget.getBoundingClientRect()
                        const part = (event.clientY - bounds.top) / bounds.height
                        const where = part < 0.3 ? 'before' : part > 0.7 ? 'after' : 'inside'
                        setBookmarkDrop((current) => current?.id === bookmark.id && current.where === where ? current : { id: bookmark.id, where })
                      }}
                      onDrop={(event) => {
                        const dragged = draggedBookmarkRef.current
                        if (!dragged || !bookmarkDrop) return
                        event.preventDefault()
                        event.stopPropagation()
                        onDropBookmark(dragged, bookmark.id, bookmarkDrop.where)
                        draggedBookmarkRef.current = null
                        setBookmarkDrop(null)
                      }}
                      onDragEnd={() => { draggedBookmarkRef.current = null; setBookmarkDrop(null) }}
                      onKeyDown={(event) => {
                        const move = event.altKey && !renaming && bookmarksEditable
                          ? ({ ArrowUp: 'up', ArrowDown: 'down', ArrowRight: 'in', ArrowLeft: 'out' } as const)[event.key as 'ArrowUp']
                          : undefined
                        if (move) {
                          event.preventDefault()
                          event.stopPropagation()
                          onMoveBookmark(bookmark.id, move)
                          return
                        }
                        if (event.key !== 'F2' || renaming || !bookmarksEditable) return
                        event.preventDefault()
                        startRename(bookmark)
                      }}
                    >
                      {renaming ? (
                        <form
                          className="bookmark-main"
                          style={{ gridColumn: '1 / -1', cursor: 'default' }}
                          onSubmit={(event) => { event.preventDefault(); finishRename(true) }}
                        >
                          <BookmarkIcon size={15} fill="currentColor" />
                          <input
                            autoFocus
                            aria-label="Bookmark name"
                            value={renameDraft}
                            maxLength={500}
                            onFocus={(event) => event.currentTarget.select()}
                            onChange={(event) => setRenameDraft(event.target.value)}
                            onBlur={() => finishRename(true)}
                            onKeyDown={(event) => {
                              // Ctrl+S keeps the new name and then saves (the app's
                              // handler sees the renamed list, rendered in between).
                              if ((event.ctrlKey || event.metaKey) && event.key.toLocaleLowerCase() === 's') {
                                finishRename(true)
                                return
                              }
                              // Typing here must not reach the document shortcuts (Delete, Ctrl+Z…).
                              event.stopPropagation()
                              if (event.key === 'Escape') { event.preventDefault(); finishRename(false) }
                              if (event.key === 'Enter') { event.preventDefault(); finishRename(true) }
                            }}
                            style={{ minWidth: 0, flex: 1, padding: '3px 6px', border: '1px solid var(--border-strong)', borderRadius: 5, font: 'inherit', fontSize: 11.5, ...titleStyle }}
                          />
                        </form>
                      ) : (
                        <button
                          type="button"
                          className="bookmark-main"
                          title={bookmark.url || (bookmarksEditable ? 'Drag to move, or Alt+Arrow keys' : undefined)}
                          // The second click of a double-click renames; it must
                          // not open a web link a second time.
                          onClick={(event) => { if (event.detail <= 1) onOpenBookmark(bookmark) }}
                          onDoubleClick={() => startRename(bookmark)}
                        >
                          {typeof bookmark.pageIndex !== 'number' && bookmark.url
                            ? <ExternalLink size={15} />
                            : <BookmarkIcon size={15} fill={typeof bookmark.pageIndex === 'number' ? 'currentColor' : 'none'} />}
                          <span>
                            <strong style={titleStyle}>{bookmark.label}</strong>
                            <small>{bookmarkTargetLabel(bookmark)}</small>
                          </span>
                        </button>
                      )}
                      {!renaming && bookmarksEditable && (
                        <>
                          <button
                            type="button"
                            className="bookmark-more"
                            title="Rename bookmark (F2)"
                            aria-label={`Rename bookmark ${bookmark.label}`}
                            onClick={() => startRename(bookmark)}
                          ><Pencil size={13} /></button>
                          <button
                            type="button"
                            className="bookmark-delete"
                            title="Remove bookmark"
                            aria-label={`Remove bookmark ${bookmark.label}`}
                            onClick={() => onDeleteBookmark(bookmark.id)}
                          ><X size={14} /></button>
                        </>
                      )}
                    </div>
                  )
                })}
            </div>
          ) : (
            <EmptyState icon={BookmarkIcon} title="No bookmarks yet" detail="Bookmarks are saved in the PDF and work in other readers." />
          )}
        </div>
      )}

      {tab === 'search' && (
        <div className="sidebar-pane search-pane">
          <form className="search-box" onSubmit={(event) => { event.preventDefault(); void runSearch() }}>
            <Search size={15} />
            <input
              ref={searchInputRef}
              autoFocus
              value={query}
              onChange={(event) => {
                searchRunRef.current += 1
                setQuery(event.target.value)
                setResults([])
                setLastSearchedQuery('')
                setActiveMatchIndex(-1)
                onActiveSearchMatch(null)
                setSearchError('')
                setSearching(false)
              }}
              onKeyDown={handleSearchKeyDown}
              placeholder="Find in document"
              aria-label="Find in document"
            />
            {query && <button type="button" aria-label="Clear search" onClick={() => { searchRunRef.current += 1; setQuery(''); setResults([]); setLastSearchedQuery(''); setActiveMatchIndex(-1); onActiveSearchMatch(null); setSearchError(''); setSearching(false); searchInputRef.current?.focus() }}><X size={13} /></button>}
          </form>
          <div className="search-status">
            {searching
              ? 'Searching…'
              : results.length
                ? `${searchOccurrences.length} matches · ${activeMatchIndex + 1} of ${searchOccurrences.length}`
                : query ? 'Press Enter to search' : 'Search every page'}
          </div>
          {searchError && <div className="inline-error">{searchError}</div>}
          {!searching && lastSearchedQuery && textlessPages > 0 && onRecognizeText && (
            <div className="search-ocr-hint" role="note">
              <span>{textlessPages === 1 ? '1 page has no searchable text — it may be scanned.' : `${textlessPages} pages have no searchable text — they may be scanned.`}</span>
              <button type="button" onClick={onRecognizeText}><ScanText size={13} aria-hidden="true" />Recognize text</button>
            </div>
          )}
          <div className="search-results">
            {results.map((result, index) => (
              <button
                key={result.pageIndex}
                type="button"
                className={cx(index === activeResultIndex && 'is-current')}
                data-search-result={index}
                aria-current={index === activeResultIndex ? 'page' : undefined}
                onClick={() => {
                  const firstOccurrence = searchOccurrences.findIndex((occurrence) => occurrence.resultIndex === index)
                  if (firstOccurrence >= 0) activateOccurrence(firstOccurrence)
                }}
              >
                <span>Page {result.pageIndex + 1}</span>
                <p>{result.excerpt}</p>
                <small>{result.count} {result.count === 1 ? 'match' : 'matches'}</small>
              </button>
            ))}
            {!searching && query && !results.length && !searchError && <EmptyState icon={Search} title="No results yet" detail="Press Enter to search the document." />}
          </div>
        </div>
      )}
    </aside>
  )
}
