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

export const sitePages = [
  {
    path: 'blog',
    title: 'Blog',
    description: 'Project updates and release notes from Apache Luovell (incubating).',
    content: `
      <article>
        <h2>Preview the unified Luovell API</h2>
        <p>One entry point groups Excel, Word, and PDF operations. The preview guide shows what changes for new code and how existing callers can keep using the current APIs.</p>
        <a href="../docs/unified-api/">Read the API preview</a>
      </article>`
  },
  {
    path: 'docs/download',
    title: 'Download',
    description: 'Install Apache Luovell software for .NET to work with spreadsheets, Word templates, and PDF documents.',
    content: `
      <section>
        <h2>ASF source releases</h2>
        <p>No Apache Luovell (incubating) source release is currently listed in the ASF distribution directories. When an ASF source release is available, this page will link to the source archive, signature, checksum, and release notes.</p>
        <p>See the ASF guide to <a href="https://www.apache.org/info/verification.html">verifying Apache software releases</a>.</p>
      </section>
      <section>
        <h2>NuGet packages</h2>
        <p>Use NuGet to install published .NET packages. These packages and historical GitHub releases are separate from ASF source releases. Check the package version and use the matching guide.</p>
        <ul>
          <li><a href="https://www.nuget.org/packages/Apache.Luovell">Apache.Luovell on NuGet</a></li>
          <li><a href="../../docs/quick-start/">MiniExcel installation and quick start</a></li>
          <li><a href="../../docs/word/">Word module installation</a></li>
          <li><a href="../../docs/pdf/">PDF module installation</a></li>
        </ul>
        <p>The <a href="../../docs/unified-api/">unified API preview</a> requires a build that includes the new entry point.</p>
      </section>
      <section>
        <h2>Release history</h2>
        <p>See the <a href="https://github.com/apache/luovell/releases">GitHub release history</a> and <a href="../../docs/releases/">upgrade guidance</a>.</p>
      </section>`
  },
  {
    path: 'community',
    title: 'Community',
    description: 'Ask questions, report issues, and contribute to Apache Luovell (incubating).',
    content: `
      <section>
        <h2>Mailing lists</h2>
        <p>Use the public development list for questions, proposals, and project decisions. Subscribe before posting so you can follow replies.</p>
        <ul>
          <li><a href="mailto:dev@luovell.apache.org">Post to the development list</a> &middot; <a href="mailto:dev-subscribe@luovell.apache.org">Subscribe to dev</a> &middot; <a href="mailto:dev-unsubscribe@luovell.apache.org">Unsubscribe from dev</a> &middot; <a href="https://lists.apache.org/list.html?dev@luovell.apache.org">Development archive</a></li>
          <li>Commit notifications (read-only) &middot; <a href="mailto:commits-subscribe@luovell.apache.org">Subscribe to commits</a> &middot; <a href="mailto:commits-unsubscribe@luovell.apache.org">Unsubscribe from commits</a> &middot; <a href="https://lists.apache.org/list.html?commits@luovell.apache.org">Commits archive</a></li>
        </ul>
      </section>
      <section>
        <h2>Contribute</h2>
        <p>You can help by reporting a reproducible issue, improving the documentation, or reviewing a change.</p>
        <ul>
          <li><a href="https://github.com/apache/luovell/issues">GitHub issues</a></li>
          <li><a href="https://github.com/apache/luovell/blob/master/CONTRIBUTING.md">Contribution guide</a></li>
          <li><a href="https://www.apache.org/foundation/policies/conduct.html">ASF Code of Conduct</a></li>
        </ul>
      </section>
      <section>
        <h2>Report a security issue</h2>
        <p>Do not post suspected vulnerabilities to the public mailing list or issue tracker. Follow the <a href="https://www.apache.org/security/">ASF vulnerability reporting guidance</a>.</p>
      </section>`
  }
]
