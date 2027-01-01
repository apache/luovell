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

The provenance check covers:

- all 126 files currently tracked below `tests/data`;
- all 17 files currently tracked below `tests/MiniWord.Tests/TestData`;
- documentation images below `docs/images`;
- sample package assets below `samples/MiniExcel.Samples.Blazor/wwwroot`;
- package and project icons below `src`.

Run the check from the repository root:

```powershell
pwsh -File eng/verify-binary-provenance.ps1
```

For every pre-existing fixture, the check requires a Git commit that introduced
it. The commit hash, author, date, and subject are therefore available from
local repository history and can be reproduced with:

```powershell
git log --follow --diff-filter=A --format=fuller -- <path>
```

Most Office fixtures are linked to issue-specific or regression-test commits,
while generated OOXML documents and screenshots were contributed alongside the
tests or documentation that consume them.

The machine-readable `test-fixture-provenance.json` file contains SHA-256,
Git-origin metadata, and a rights-review status for all 143 test fixtures:

- 23 neutral or data-only fixtures are `project-generated`;
- 120 pre-existing Office files are `pmc-review-required`.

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
| Issue-reproduction Office files and embedded media | Git origin is recorded; any third-party material embedded by the original submitter remains subject to PMC review |

Issue-reproduction files and their embedded material remain disclosed in
`DISCLAIMER-WIP`. New binary files require a provenance review before
`DISCLAIMER-WIP` is updated or the file is admitted to an ASF release.

## Repository strategy

The project keeps the test corpus in this repository so the source release
remains self-contained and can be built and tested without downloading an
uncontrolled external test-data repository. There is currently no external
test-data repository.

Files without sufficient rights evidence must either be replaced by a
project-generated fixture, removed from the release and its tests, or remain
explicitly disclosed for PMC review under the work-in-progress disclaimer.
