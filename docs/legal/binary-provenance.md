<!--
  Licensed to the Apache Software Foundation (ASF) under one
  or more contributor license agreements.  See the NOTICE file
  distributed with this work for additional information
  regarding copyright ownership.  The ASF licenses this file
  to you under the Apache License, Version 2.0 (the
  "License"); you may not use this file except in compliance
  with the License.  You may obtain a copy of the License at

    http://www.apache.org/licenses/LICENSE-2.0

  Unless required by applicable law or agreed to in writing,
  software distributed under the License is distributed on an
  "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
  KIND, either express or implied.  See the License for the
  specific language governing permissions and limitations
  under the License.
-->

# Binary and test-fixture provenance

This inventory records the review status of binary and generated-looking content
included in the source release. It is not a substitute for Apache Software Grant
Agreement, contributor license agreement, or individual third-party permission
records.

## Inventory coverage

The provenance check scans the whole Git repository for tracked or newly added
files with known binary extensions. This avoids relying on a directory allowlist
that could miss a binary outside the test-data folders. The Apache package logo
and the strong-name key used by package builds are validated separately.

Run the check from the repository root:

```powershell
pwsh -File eng/verify-binary-provenance.ps1
```

For every retained fixture, the manifest records a SHA-256 and its review status.
For historical review references, an introduction commit can be
reproduced with:

```powershell
git log --follow --diff-filter=A --format=fuller -- <path>
```

XLSX regression cases are generated at test runtime by
`tests/MiniExcel.Tests.Common/Utils/WorkbookFixture.cs` and
`TemplateFixture.cs`. The generated packages preserve the OpenXML structures,
malformations, and template semantics exercised by the corresponding tests
without retaining historical Office binaries. Screenshots and data/image
fixtures were contributed alongside the tests or documentation that consume
them.

The machine-readable `test-fixture-provenance.json` file contains SHA-256 and
provenance metadata for all 23 retained test fixtures:

- all 23 retained data/image fixtures are `project-generated`;
- no retained XLSX fixture depends on historical Office binary provenance.

Unreferenced Office outputs, media, and extracted OOXML directories were removed
instead of being retained solely because they had once been generated or
attached to an issue. Brand-logo fixtures were replaced with project-generated
neutral images.

## Known third-party and trademark content

| Content | Status |
| --- | --- |
| ExcelNumberFormat-derived source | MIT; the complete license is appended to the root `LICENSE` file |
| ExcelDataReader-derived source | MIT; the complete license is appended to the root `LICENSE` file |
| `tests/data/images/test-image-*.png` | Generated geometrically by this project; these files contain no third-party logos |
| `src/logo_asf.png` | Official ASF logo used for Luovell package branding; retained as Apache trademark material |
| `src/miniexcel.snk` | Project strong-name key introduced by the project signing setup |
| Historical XLSX test files | Removed; all consumers use deterministic project-generated OOXML |
| Historical DOCX/XLS/XLSM test files | Removed and replaced with test-time generation |

New binary files require provenance review before admission to an ASF release.

## Repository strategy

The project keeps the test corpus in this repository so the source release
remains self-contained and can be built and tested without downloading an
uncontrolled external test-data repository. There is currently no external
test-data repository.

Files without sufficient rights evidence must be replaced by a
project-generated fixture, removed from the release and its tests, or disclosed
accurately in `DISCLAIMER-WIP`.
