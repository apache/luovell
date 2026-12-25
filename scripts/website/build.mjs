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
import { sitePages } from './site-pages.mjs'
import * as zh from './zh-cn.mjs'

const repo = new URL('../../', import.meta.url)
const output = new URL('website/', repo)
const source = 'https://github.com/apache/luovell/blob/master/'
const readmeSource = 'https://github.com/apache/luovell/blob/web/README.md'
const [readme, homepage] = await Promise.all([
  readFile(new URL('README.md', repo), 'utf8'),
  readFile(new URL('website/index.html', repo), 'utf8')
])
const header = homepage.match(/^  <header class="site-header">[\s\S]+?^  <\/header>/m)?.[0]
const footer = homepage.match(/^  <footer class="site-footer">[\s\S]+?^  <\/footer>/m)?.[0]
if (!header || !footer) throw new Error('The shared website header or footer was not found')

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
const siteBase = path => '../'.repeat(path.split('/').filter(Boolean).length)

function documentHtml({ path, title, description, active, body, docs = false, chinese = false }) {
  const base = siteBase(chinese ? `zh-cn/${path}` : path)
  const sectionBase = chinese ? `${base}zh-cn/` : base
  const language = chinese ? 'zh-CN' : 'en'
  let localizedHeader = header.replace(/href="[^"]+" lang="(en|zh-CN)" hreflang="\1"(?: aria-current="true")?/g,
    (_, lang) => `href="${base}${lang === 'zh-CN' ? 'zh-cn/' : ''}${path}" lang="${lang}" hreflang="${lang}"${lang === language ? ' aria-current="true"' : ''}`)
  let localizedFooter = footer
  if (chinese) {
    const translate = markup => markup.replace(/>([^<>]+)</g, (_, text) => `>${zh.chrome[text] ?? text}<`)
    localizedHeader = translate(localizedHeader.replace('aria-label="Primary navigation"', 'aria-label="主导航"'))
    localizedFooter = translate(footer)
      .replace('aria-label="Apache Software Foundation links"', 'aria-label="Apache 软件基金会链接"')
      .replace('alt="Powered by Apache Incubator"', 'alt="由 Apache 孵化器支持"')
      .replace(/(<p class="disclaimer">)[\s\S]*?(<\/p>)/, '$1Apache Luovell 是 Apache 软件基金会（ASF）旗下由 Apache 孵化器发起并支持的孵化项目。新加入的项目必须经过孵化，直至评审确认其基础设施、沟通与决策流程达到其他成熟 Apache 项目的标准。孵化状态并不一定反映代码的完整性或稳定性，但表示该项目尚未获得 ASF 的正式认可。$2')
      .replace(/(<p class="copyright">)[\s\S]*?(<\/p>)/, '$1版权所有 &copy; 2026 Apache 软件基金会，依据 <a href="https://www.apache.org/licenses/LICENSE-2.0">Apache 许可证 2.0 版</a>发布。$2')
      .replace(/(<p class="trademarks">)[\s\S]*?(<\/p>)/, '$1Apache、Apache Luovell、Luovell、Apache 羽毛标志和 Apache 孵化器标志均为 Apache 软件基金会的商标或注册商标。$2')
  }
  let markedCurrent = false
  const rebase = markup => markup.replace(/\b(href|src)="(?![a-z]+:|#)([^"]+)"(?! lang=)/g, (_, attr, url) => {
    const current = !markedCurrent && attr === 'href' && url === active
    if (current) markedCurrent = true
    const prefix = attr === 'href' ? sectionBase : base
    return `${attr}="${prefix}${url === './' ? '' : url}"${current ? ` aria-current="${docs && path !== 'docs/' ? 'location' : 'page'}"` : ''}`
  })
  return `<!doctype html>
<html lang="${language}">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="description" content="${escape(description)}">
  <meta http-equiv="Content-Security-Policy" content="default-src 'self'; base-uri 'none'; form-action 'none'; object-src 'none'">
  <title>${escape(title)} | Apache Luovell${chinese ? '（孵化中）' : ' (incubating)'}</title>
  <link rel="icon" href="${base}favicon.svg" type="image/svg+xml" sizes="any">
  <link rel="alternate" hreflang="en" href="${base}${path}">
  <link rel="alternate" hreflang="zh-CN" href="${base}zh-cn/${path}">
  <link rel="stylesheet" href="${base}styles.css">
  ${docs ? `<link rel="stylesheet" href="${base}docs.css">` : ''}
</head>
<body>
  <a class="skip-link" href="#main-content">${chinese ? '跳到正文' : 'Skip to content'}</a>
${rebase(localizedHeader)}
${body}
${rebase(localizedFooter)}
  <script src="${base}navigation.js" defer></script>
</body>
</html>
`
}

function render(page, index, chinese = false) {
  const path = `docs/${page.path ? `${page.path}/` : ''}`
  const base = siteBase(chinese ? `zh-cn/${path}` : path)
  const sectionBase = chinese ? `${base}zh-cn/` : base
  const title = chinese ? zh.docs[page.path][0] : page.title
  const renderer = new marked.Renderer()
  const toc = []

  function resolve(href) {
    if (chinese && href.startsWith('@docs/')) return `${sectionBase}${href.slice(1)}`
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
    const entry = chinese
      ? { id: localizedSlugger.slug(token.text), title: token.text, level: token.depth, inline: token.tokens }
      : headings.get(token)
    toc.push(entry)
    return `<h${entry.level} id="${escape(entry.id)}">${this.parser.parseInline(entry.inline)}</h${entry.level}>\n`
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

  const localizedSlugger = new GithubSlugger()
  const content = marked.parser(chinese ? marked.lexer(zh.docs[page.path][1]) : page.tokens, { renderer })
  const link = target => `<a href="${route(sectionBase, target)}"${target === page ? ' aria-current="page"' : ''}>${chinese ? zh.docs[target.path][0] : target.title}</a>`
  const sidebar = groups.map(([label, entries], index) => {
    const download = index === 0 ? `<li><a href="${sectionBase}docs/download/">${chinese ? '下载' : 'Download'}</a></li>` : ''
    return `<p>${chinese ? zh.groupTitles[index] : label}</p><ul>${entries.map(entry => `<li>${link(entry)}</li>`).join('')}${download}</ul>`
  }).join('')
  const contents = `<ul>${toc.map(({ id, title, level }) => `<li class="toc-level-${level}"><a href="#${escape(id)}">${escape(title)}</a></li>`).join('')}</ul>`
  const navLabel = chinese ? '文档导航' : 'Documentation navigation'
  const tocLabel = chinese ? '本页目录' : 'On this page'

  return documentHtml({ path, title, chinese, description: chinese ? `Apache Luovell（孵化中）文档：${title}` : `${title} documentation for Apache Luovell (incubating).`, active: 'docs/', docs: true, body: `
  <div class="docs-layout">
    <div class="docs-sidebar" role="navigation" aria-label="${navLabel}">
      ${sidebar}
    </div>
    <details class="docs-mobile-nav">
      <summary>${chinese ? '浏览文档' : 'Browse documentation'}</summary>
      <div role="navigation" aria-label="${navLabel}">${sidebar}</div>
    </details>
    <main id="main-content" class="docs-content">
      <p class="eyebrow"><a href="${sectionBase}docs/">${chinese ? '文档' : 'Documentation'}</a> / ${title}</p>
      <h1>${title}</h1>
      ${page.path || chinese ? '' : '<p>Apache Luovell (incubating) is a .NET library for spreadsheets, Word templates, and PDF generation and conversion.</p>'}
      <details class="docs-mobile-toc">
        <summary>${tocLabel}</summary>
        ${contents}
      </details>
      ${content}
      <p class="docs-source">${chinese ? `<a href="${base}${path}" hreflang="en">查看完整英文参考</a>` : `<a href="${readmeSource}#${toc[0].id}">View this section on GitHub</a>`}</p>
      <div class="docs-pagination" role="navigation" aria-label="${chinese ? '文档页面' : 'Documentation pages'}">
        ${index > 0 ? `<div>${chinese ? '上一篇' : 'Previous'}<br>${link(pages[index - 1])}</div>` : ''}
        ${index < pages.length - 1 ? `<div>${chinese ? '下一篇' : 'Next'}<br>${link(pages[index + 1])}</div>` : ''}
      </div>
    </main>
    <aside class="docs-toc" aria-label="${tocLabel}">
      <p>${tocLabel}</p>
      ${contents}
    </aside>
  </div>` })
}

const rendered = pages.flatMap((page, index) => [
  [`docs/${page.path}`, render(page, index)],
  [`zh-cn/docs/${page.path}`, render(page, index, true)]
])
for (const [chinese, entries] of [[false, sitePages.map(({ path, title, description, content }) => [path, title, description, content])], [true, zh.sitePages]]) {
  for (const [path, title, description, content] of entries) {
    rendered.push([chinese ? `zh-cn/${path}` : path, documentHtml({
      path: path ? `${path}/` : '', title, description, chinese, active: path ? `${path}/` : '', body: `
  <main class="section site-content" id="main-content">
    <p class="eyebrow">${chinese ? 'Apache Luovell（孵化中）' : 'Apache Luovell (incubating)'}</p>
    <h1>${title}</h1>
    <p class="page-intro">${description}</p>
${content}
  </main>`
    })])
  }
}
for (const [path, html] of rendered) {
  const directory = new URL(`${path.replace(/\/$/, '')}/`, output)
  await mkdir(directory, { recursive: true })
  await writeFile(new URL('index.html', directory), html)
}
await mkdir(new URL('docs/images/', output), { recursive: true })
for (const image of images) {
  await copyFile(new URL(`docs/images/${image}`, repo), new URL(`docs/images/${image}`, output))
}
console.log(`Built ${rendered.length} English and Simplified Chinese pages, and copied ${images.size} local images`)
