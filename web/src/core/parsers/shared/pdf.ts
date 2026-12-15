// PDF 文本项统一读取。农行按 x/y 抓行，工行按 axis/cross 抓旋转页，
// 两种坐标都从同一份原始 transform 派生；pdfjs 会 detach buffer，每次读取用副本。

import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs'
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'
import type { PdfData, PdfTextItem } from '../types'

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl

export async function readPdf(buffer: ArrayBuffer): Promise<PdfData> {
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buffer.slice(0)) }).promise
  try {
    const pages: PdfTextItem[][] = []
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p)
      const content = await page.getTextContent()
      const height = page.view[3]
      const items: PdfTextItem[] = []
      for (const item of content.items) {
        if (!('str' in item) || !item.str.trim()) continue
        const t = item.transform
        items.push({
          str: item.str,
          x: t[4],
          y: height - t[5],
          axis: t[4],
          cross: t[5] + (item.width || 0) / 2,
          dirX: t[2],
          dirY: t[3],
        })
      }
      pages.push(items)
    }
    return { pages, text: pages.flat().map(i => i.str).join('\n') }
  } finally {
    await doc.destroy()
  }
}
