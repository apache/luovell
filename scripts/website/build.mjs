/*
 * Licensed to the Apache Software Foundation (ASF) under one
 * or more contributor license agreements. See the NOTICE file
 * distributed with this work for additional information
 * regarding copyright ownership. The ASF licenses this file
 * to you under the Apache License, Version 2.0 (the
 * "License"); you may not use this file except in compliance
 * with the License. You may obtain a copy of the License at
 *
 *   http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing,
 * software distributed under the License is distributed on an
 * "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
 * KIND, either express or implied. See the License for the
 * specific language governing permissions and limitations
 * under the License.
 */

import { copyFile, mkdir, readFile, writeFile } from 'node:fs/promises'
import GithubSlugger from 'github-slugger'
import { marked } from 'marked'

const repo = new URL('../../', import.meta.url)
const output = new URL('website/docs/', repo)
const source = 'https://github.com/apache/luovell/blob/master/'
const readmeSource = 'https://github.com/apache/luovell/blob/web/README.md'
const [readme, homepage] = await Promise.all([
  readFile(new URL('README.md', repo), 'utf8'),
  readFile(new URL('website/index.html', repo), 'utf8')
])
const footer = homepage.match(/^  <footer>[\s\S]+?^  <\/footer>/m)?.[0]
if (!footer) throw new Error('The website footer was not found')

const groups = [
  ['Getting started', [
    ['', 'Introduction', 'what-you-can-do', 'documentation-for-ai-agents'],
    ['unified-api', 'Unified API preview', 'unified-api-preview'],
    ['quick-start', 'Excel quick start', 'installation', 'quickstart']
  ]],
  ['Excel', [
    ['excel', 'Excel overview', 'excel-module', 'features'],
    ['excel/import', 'Query and import', 'docs-import'],
    ['excel/export', 'Create and export', 'docs-export'],
    ['excel/templates', 'Fill templates', 'docs-template'],
    ['excel/editing', 'Edit workbooks', 'docs-editing'],
    ['excel/configuration', 'Attributes and configuration', 'docs-attributes'],
    ['excel/mapping', 'Fluent cell mapping', 'docs-mapping'],
    ['excel/csv', 'CSV', 'docs-csv'],
    ['excel/other', 'Other Excel features', 'docs-other']
  ]],
  ['Word', [['word', 'Word templates', 'word-module']]],
  ['PDF', [['pdf', 'Office to PDF', 'pdf-module']]],
  ['Reference', [
    ['releases', 'Releases and upgrades', 'release-notes'],
    ['performance', 'Performance', 'performance'],
    ['faq', 'Excel FAQ', 'docs-faq', 'docs-limitations']
  ]]
].map(([label, entries]) => [label, entries.map(([path, title, ...sections]) => ({ path, title, sections }))])
const pages = groups.flatMap(([, entries]) => entries)
const sections = new Map()
const headings = new Map()
const slugger = new GithubSlugger()
const aliases = new Map([['usage', 'installation'], ['documentation', 'docs-import']])
let current

for (const token of marked.lexer(readme)) {
  if (token.type === 'heading') {
    const alias = token.text.match(/\s+<a name="([\w-]+)"\s*\/>\s*$/)
    const text = alias ? token.text.slice(0, alias.index).trimEnd() : token.text
    const inline = alias ? marked.Lexer.lexInline(text) : token.tokens
    const title = marked.Parser.parseInline(inline, { renderer: new marked.TextRenderer() })
    const slug = slugger.slug(title)
    const id = alias?.[1] ?? slug
    if (alias) aliases.set(slug, id)
    if (token.depth <= 3) {
      current = { depth: token.depth, tokens: [] }
      sections.set(id, current)
    }
    headings.set(token, { id, title, inline })
  }
  current?.tokens.push(token)
}

const locations = new Map()
for (const page of pages) {
  page.tokens = page.sections.flatMap(id => {
    const section = sections.get(id)
    if (!section) throw new Error(`Missing README section: ${id}`)
    return section.tokens.map(token => {
      const heading = headings.get(token)
      if (heading) {
        heading.level = token.depth - section.depth + 2
        locations.set(heading.id, page)
      }
      return token
    })
  })
}

const escape = text => text.replace(/[&<>"']/g, char => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
})[char])
const images = new Set()
const route = (base, page) => `${base}docs/${page.path ? `${page.path}/` : ''}`

function render(page, index) {
  const base = '../'.repeat(page.path ? page.path.split('/').length + 1 : 1)
  const renderer = new marked.Renderer()
  const toc = []

  function resolve(href) {
    if (href.startsWith('#')) {
      const fragment = decodeURIComponent(href.slice(1))
      const id = aliases.get(fragment) ?? fragment
      const target = locations.get(id)
      if (!target) throw new Error(`Unresolved README anchor: ${href}`)
      return `${target === page ? '' : route(base, target)}#${id}`
    }
    if (href === 'docs') return `${source}docs/README.md`
    const url = new URL(href, source)
    if (!['https:', 'http:', 'mailto:'].includes(url.protocol)) {
      throw new Error(`Unsupported URL: ${href}`)
    }
    return url.href
  }

  function image(href, text) {
    const name = href.match(/^docs\/images\/([\w.-]+\.png)$/)?.[1]
    if (name) {
      images.add(name)
      return `<img src="${base}docs/images/${name}" alt="${escape(text)}" loading="lazy">`
    }
    return `<a href="${escape(resolve(href))}">View screenshot${/^image$/i.test(text) || !text ? '' : `: ${escape(text.replaceAll('_', ' '))}`}</a>`
  }

  renderer.image = ({ href, text }) => image(href, text)
  renderer.html = ({ text }) => {
    const tag = text.trim()
    const src = tag.match(/^<img\b[^>]*\bsrc="([^"]+)"[^>]*\/?>$/i)?.[1]
    if (src) return `<p>${image(src, tag.match(/\balt="([^"]*)"/)?.[1] ?? '')}</p>`
    if (/^<br\s*\/?>$/i.test(tag)) return '<br>'
    return escape(text)
  }
  renderer.link = function ({ href, tokens }) {
    return `<a href="${escape(resolve(href))}">${this.parser.parseInline(tokens)}</a>`
  }
  renderer.heading = function (token) {
    const { id, title, level, inline } = headings.get(token)
    toc.push({ id, title, level })
    return `<h${level} id="${escape(id)}">${this.parser.parseInline(inline)}</h${level}>\n`
  }
  const renderTable = renderer.table
  renderer.table = function (token) {
    return `<div class="docs-table">${renderTable.call(this, token)}</div>`
  }
  const renderCode = renderer.code
  renderer.code = function (token) {
    if (token.lang === 'mermaid') {
      return `<p><a href="${readmeSource}#excel-module">View the streaming diagram in the README</a>.</p>`
    }
    return renderCode.call(this, token)
  }

  const content = marked.parser(page.tokens, { renderer })
  const link = target => `<a href="${route(base, target)}"${target === page ? ' aria-current="page"' : ''}>${target.title}</a>`
  const sidebar = groups.map(([label, entries]) => `<p>${label}</p><ul>${entries.map(entry => `<li>${link(entry)}</li>`).join('')}</ul>`).join('')
  const contents = `<ul>${toc.map(({ id, title, level }) => `<li class="toc-level-${level}"><a href="#${escape(id)}">${escape(title)}</a></li>`).join('')}</ul>`

  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta http-equiv="Content-Security-Policy" content="default-src 'self'; base-uri 'none'; form-action 'none'; object-src 'none'">
  <title>${page.title} | Apache Luovell (incubating)</title>
  <link rel="stylesheet" href="${base}styles.css">
  <link rel="stylesheet" href="${base}docs.css">
</head>
<body>
  <a class="skip-link" href="#main-content">Skip to content</a>
  <header>
    <nav aria-label="Primary navigation">
      <a class="brand" href="${base}">
        <span class="brand-mark" aria-hidden="true"><img src="${base}images/luovell-mark.webp" alt=""></span>
        Apache Luovell
      </a>
    </nav>
  </header>
  <div class="docs-layout">
    <div class="docs-sidebar" role="navigation" aria-label="Documentation navigation">
      ${sidebar}
    </div>
    <details class="docs-mobile-nav">
      <summary>Browse documentation</summary>
      <div role="navigation" aria-label="Documentation navigation">${sidebar}</div>
    </details>
    <main id="main-content" class="docs-content">
      <p class="eyebrow"><a href="${base}docs/">Documentation</a> / ${page.title}</p>
      <h1>${page.title}</h1>
      ${page.path ? '' : '<p>Apache Luovell (incubating) is a .NET library for spreadsheets, Word templates, and PDF generation and conversion.</p>'}
      <details class="docs-mobile-toc">
        <summary>On this page</summary>
        ${contents}
      </details>
      ${content}
      <p class="docs-source"><a href="${readmeSource}#${toc[0].id}">View this section on GitHub</a></p>
      <div class="docs-pagination" role="navigation" aria-label="Documentation pages">
        ${index > 0 ? `<div>Previous<br>${link(pages[index - 1])}</div>` : ''}
        ${index < pages.length - 1 ? `<div>Next<br>${link(pages[index + 1])}</div>` : ''}
      </div>
    </main>
    <aside class="docs-toc" aria-label="On this page">
      <p>On this page</p>
      ${contents}
    </aside>
  </div>
${footer}
</body>
</html>
`
}

const rendered = pages.map((page, index) => [page, render(page, index)])
for (const [page, html] of rendered) {
  const directory = page.path ? new URL(`${page.path}/`, output) : output
  await mkdir(directory, { recursive: true })
  await writeFile(new URL('index.html', directory), html)
}
await mkdir(new URL('images/', output), { recursive: true })
for (const image of images) {
  await copyFile(new URL(`docs/images/${image}`, repo), new URL(`images/${image}`, output))
}
console.log(`Built ${pages.length} documentation pages and copied ${images.size} local images`)
