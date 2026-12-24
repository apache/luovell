# Contributing to Apache Luovell

Apache Luovell is an Apache Incubator project. Contributions are welcome under
the terms of the Apache License 2.0 and are governed by the
[ASF contributor agreements](https://www.apache.org/legal/contributor-agreements.html).

## Report issues and propose changes

Use the [issue tracker](https://github.com/apache/luovell/issues) to report bugs
and request enhancements. Search existing issues before opening a new one.

When reporting a bug, include:

- The affected Luovell version
- The target framework and operating system
- Expected and actual behavior
- A minimal reproduction
- Relevant logs or stack traces

Create or reference an issue before opening a pull request unless the change is
purely editorial.

## Set up the project

Clone the repository and use a .NET SDK that supports the target frameworks in
the solution. Restore dependencies and run the relevant tests:

```sh
dotnet restore Luovell.slnx
dotnet test Luovell.slnx --no-restore
```

## Submit a pull request

- Create a focused branch with a descriptive name
- Keep commits logically grouped and avoid unrelated changes
- Add or update tests for behavior changes
- Update documentation for public API or workflow changes
- Run the relevant build and tests before submitting
- Reference the related issue in the pull request description

Pull requests are reviewed by project committers and contributors. Review
feedback should be addressed in follow-up commits unless the repository policy
requires another approach.

## AI-assisted contributions

AI assistance is permitted. Contributors remain responsible for reviewing,
testing, and understanding every submitted change, including its security,
licensing, and compatibility implications.

## Communication

Use GitHub issues for tracked work and
[GitHub Discussions](https://github.com/apache/luovell/discussions) for broader
questions. Project mailing-list details are available through the
[Apache Luovell website](https://luovell.apache.org/).
