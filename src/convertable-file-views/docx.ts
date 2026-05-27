import * as mammoth from "mammoth"
import { renderAsync } from 'docx-preview'
import ConvertibleFileView from "src/core/convertible-file-view"
import FileUtils from "src/utils/file-utils"
import ObsidianTurndown from "src/utils/obsidian-turndown"
import { htmlToMarkdown, TFile } from "obsidian"
import MimeUtils from "src/utils/mime-utils"
import DocxerPlugin from "src/main"

export default class DocxFileView extends ConvertibleFileView {
  static readonly VIEW_TYPE_ID = "docx-view"

  getViewType(): string {
    return DocxFileView.VIEW_TYPE_ID
  }

  static async getFilePreview(plugin: DocxerPlugin, file: TFile | null): Promise<HTMLElement | null> {
    if (!file) return null

    const view = document.createElement("div")

    const fileBuffer = await plugin.app.vault.readBinary(file)
    await renderAsync(fileBuffer, view, view, {
      renderComments: plugin.settings.getSetting("importComments"),
    })

    const docxWrapper = view.querySelector(".docx-wrapper") as HTMLElement | null
    if (!docxWrapper) return view

    const docx = docxWrapper.querySelector(".docx") as HTMLElement | null
    if (!docx) return view

    new ResizeObserver(() => {
      const scale = Math.min(1, view.clientWidth / docx.clientWidth)
      docxWrapper.style.transform = `scale(${scale})`
    }).observe(view)

    return view
  }

  async getFilePreview(): Promise<HTMLElement | null> {
    return DocxFileView.getFilePreview(this.plugin, this.file)
  }

  /**
   * Fix #17: Pre-process mammoth HTML to convert Word footnotes into
   * standard HTML footnote format that turndown / htmlToMarkdown can handle.
   *
   * Mammoth produces:
   *   <a href="#_ftn1" id="_ftnref1"><sup>1</sup></a>  (reference)
   *   <div id="_ftn1"><p><a href="#_ftnref1">[1]</a> text</p></div>  (definition)
   *
   * We rewrite these into:
   *   <sup data-footnote-ref="1">[1]</sup>  (reference)
   *   <div data-footnote="1">[1] text</div>  (definition)
   */
  private static fixFootnotes(html: string): string {
    // Extract footnote definitions: <div id="_ftnN">...</div>
    const fnDefRegex = /<div\s+id="_ftn(\d+)"[^>]*>([\s\S]*?)<\/div>/gi
    const fnMap = new Map<string, string>()

    let match: RegExpExecArray | null
    while ((match = fnDefRegex.exec(html)) !== null) {
      const num = match[1]
      // Strip the back-link <a href="#_ftnrefN">[N]</a> from definition content
      let content = match[2]
      content = content.replace(/<a\s+href="#_ftnref\d+"[^>]*>\[?\d*\]?<\/a>/gi, "")
      content = content.trim()
      fnMap.set(num, content)
    }

    if (fnMap.size === 0) return html

    // Replace footnote references with cleaner markup
    let result = html.replace(
      /<a\s+href="#_ftn(\d+)"\s+id="_ftnref\d+"[^>]*>([\s\S]*?)<\/a>/gi,
      (_m, num, inner) => {
        return `<sup data-footnote-ref="${num}">[${num}]</sup>`
      }
    )

    // Replace footnote definitions with cleaner markup
    result = result.replace(fnDefRegex, (_m, num, _content) => {
      const defContent = fnMap.get(num) || ""
      return `<div data-footnote="${num}"><strong>[${num}]</strong> ${defContent}</div>`
    })

    return result
  }

  /**
   * Post-process markdown to ensure footnotes are in proper Obsidian format.
   * Converts patterns like [^1]: text from HTML footnotes into clean markdown footnotes.
   */
  private static fixFootnoteMarkdown(markdown: string): string {
    // Fix broken footnote references that mammoth/turndown may mangle
    // Pattern: (#^[1)]|Comment #[ 1]])  ->  [^1]
    markdown = markdown.replace(
      /\(#\^\[(\d+)\)\|Comment\s*#\[?\s*\d+\s*\]?\]\)/g,
      "[^$1]"
    )

    // Also fix simpler mangled patterns: [^ [1]] or similar
    markdown = markdown.replace(
      /\[\^\s*\[(\d+)\]\]/g,
      "[^$1]"
    )

    // Fix footnote back-references that may appear as raw HTML links
    // <a href="#_ftnref1">[1]</a> -> [^1]
    markdown = markdown.replace(
      /\[?\[?\d*\]?\]?\(#_ftnref\d+\)/g,
      ""
    )

    return markdown
  }

  async getMarkdownContent(attachmentsDirectory: string): Promise<string | null> {
    if (!this.file) return null

    // Convert DOCX to HTML
    const fileBuffer = await this.app.vault.readBinary(this.file)
    const embedImageData = this.plugin.settings.getSetting("embedImageData")
    const ignoreAttachments = this.plugin.settings.getSetting("ignoreAttachments")
    
    const conversionOptions: any = {
      styleMap: this.plugin.settings.getSetting("importComments") ? ["comment-reference => sup"] : undefined,
    }
    
    /**
     * IMAGE CONVERSION STATE MACHINE
     * Based on settings, handle images in one of three ways:
     * 
     * 1. IGNORE state (ignoreAttachments=true)
     *    - Skip all image processing
     *    - Return placeholder text only
     *    - No files or data created
     * 
     * 2. EMBED state (embedImageData=true, ignoreAttachments=false)
     *    - Convert images to base64 data URLs
     *    - Embed directly in markdown
     *    - No external files created
     * 
     * 3. DEFAULT state (both false)
     *    - Extract images to separate files
     *    - Create attachment folders as configured
     *    - Standard Obsidian behavior
     */
    if (ignoreAttachments) {
      // IGNORE state: Completely skip images
      conversionOptions.convertImage = mammoth.images.imgElement(async (image: any) => {
        const altText = image.altText || "image"
        console.debug(`Ignoring image: ${altText}`)
        // Return just the alt text as a placeholder - no image element
        return { src: "", alt: `[Image: ${altText}]` }
      })
    } else if (embedImageData) {
      // EMBED state: Convert to base64 data URLs
      conversionOptions.convertImage = mammoth.images.dataUri
    } else {
      // DEFAULT state: Extract to files
      // Fix #23: Add try-catch per image so one failure doesn't break all subsequent images
      conversionOptions.convertImage = mammoth.images.imgElement(async (image: any) => {
        try {
          console.debug(`Extracting image ${image.altText ?? ""}`)
          const imageBinary = await image.read()

          const fallbackFilename = this.plugin.settings.getSetting("fallbackAttachmentName")
          let attachmentFilename = this.file?.name.replace(/\.docx$/, "") ?? ""
          if (this.plugin.settings.getSetting("useImageAltAsFilename"))
            attachmentFilename = image.altText?.replace(/\n/g, " ") ?? ""
          const fileExtension = MimeUtils.EXTENSIONS[image.contentType] ?? "png"

          const path = await FileUtils.createBinary(this.app, attachmentsDirectory, attachmentFilename, fallbackFilename, fileExtension, imageBinary)
          console.debug(`Extracted image to ${path}`)

          return { src: path.contains(" ") ? `<${path}>` : path, alt: attachmentFilename }
        } catch (err) {
          // Fix #23: On failure, return a broken-image placeholder instead of crashing
          console.error(`Failed to extract image "${image.altText ?? "unknown"}":`, err)
          const altText = image.altText || "image"
          return { src: "", alt: `[Failed: ${altText}]` }
        }
      })
    }
    
    const html = await mammoth.convertToHtml({ arrayBuffer: fileBuffer }, conversionOptions)

    // Fix #17: Pre-process footnotes from mammoth HTML
    const fixedHtml = DocxFileView.fixFootnotes(html.value)

    // Convert HTML to Markdown
    let markdown
    if (!this.plugin.settings.getSetting("importComments")) {
      markdown = htmlToMarkdown(fixedHtml)
    } else {
      const turndownService = ObsidianTurndown.getService()

      turndownService.addRule('comments-sup', {
        filter: ['sup'],
        replacement: function (content, node: HTMLElement) {
          // Fix #17: Handle footnote references with data-footnote-ref attribute
          const footnoteRef = node.getAttribute('data-footnote-ref')
          if (footnoteRef) {
            return `[^${footnoteRef}]`
          }

          // [[MS2]](#comment-1) -> MS
          const author = content.match(/\[\[(\D+)\d*\]/)?.[1] ?? "Unknown Author"
          // [[MS2]](#comment-1) -> 2
          const commentNumber = content.match(/(\d+)/)?.[1] ?? "1"
          // [[MS2]](#comment-1) -> comment-1
          const commentId = content.match(/#([^\)]+)/)?.[1] ?? "comment-0"

          return ` ([[#^${commentId}|Comment ${author} ${commentNumber}]])`
        }
      })

      // Fix #17: Rule for footnote definitions with data-footnote attribute
      turndownService.addRule('footnote-definition', {
        filter: function (node) {
          return !!(node.nodeName === 'DIV' && node.getAttribute('data-footnote'))
        },
        replacement: function (content, node: HTMLElement) {
          const num = node.getAttribute('data-footnote')
          return `\n[^${num}]: ${content.trim()}`
        }
      })

      // Rule for internal TOC links (links starting with #)
      turndownService.addRule('internalLink', {
        filter: function (node, options) {
          // Check if it's an 'a' tag with an 'href' starting with '#'
          return !!(node.nodeName === 'A' && node.getAttribute('href')?.startsWith('#'))
        },
        replacement: function (content, node: HTMLAnchorElement) {
          const linkText = content.trim()
          if (linkText) return `[[#${linkText}]]`

          // Fallback if link text is empty - try using the href target ID directly
          const href = node.getAttribute('href') || ''
          console.warn(`Internal link with href "${href}" has no text content. Creating link to target ID.`)
          return `[[${href}]]` // Link to the raw href target (e.g., [[#_Toc12345]])
        }
      })

      turndownService.addRule('comments-description-list', {
        filter: ['dl'],
        replacement: function (content) {
          console.log(content)
          /*
          Comment [MS1]

          Hey [↑](#comment-ref-0)

          Comment [AD2]

          Test comment 2 [↑](#comment-ref-1)
          */
          const comments = content.match(/Comment \[(\D+)\d+\]\n\n[\s\S]+? \[.\]\(#comment-ref-(\d+)\)/g)
          if (!comments) return content

          const commentsCallouts = comments.map((comment) => {
            const author = comment.match(/Comment \[(\D+)\d+\]/)?.[1] ?? "Unknown Author"
            const number = comment.match(/Comment \[\D+(\d+)\]/)?.[1] ?? "1"
            const id = comment.match(/Comment \[\D+\d+\]\n\n[\s\S]+? \[.\]\(#comment-ref-(\d+)\)/)?.[1] ?? "0"
            const content = comment.match(/Comment \[\D+\d+\]\n\n([\s\S]+?) \[.\]\(#comment-ref-\d+\)/)?.[1] ?? ""

            return (
                `>[!QUOTE] **Comment ${author} ${number}**\n`
              + `> ${content}\n`
              + `^comment-${id}`
            )
          })

          return "---" + "\n\n" + commentsCallouts.join("\n\n")
        }
      })

      markdown = turndownService.turndown(fixedHtml)
    }

    // Fix #17: Post-process to clean up any remaining mangled footnote patterns
    markdown = DocxFileView.fixFootnoteMarkdown(markdown)

    return markdown
  }
}
