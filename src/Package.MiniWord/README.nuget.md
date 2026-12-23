# MiniWord compatibility package

MiniWord has been donated to the Apache Incubator and is now [Apache Luovell (incubating)](https://github.com/apache/luovell).

This package contains no implementation assembly. It depends on `Apache.Luovell` and preserves the existing `MiniWord` API.

New projects should install `Apache.Luovell` directly:

```console
dotnet add package Apache.Luovell
```

Existing projects can replace the `MiniWord` PackageReference with `Apache.Luovell` without changing their source code.

## Compatibility period

New `MiniWord` compatibility package versions are planned for the next three Luovell releases. Calls to the legacy APIs produce C# obsolete warnings directing users to `Apache.Luovell.Luovell.Word`. After the compatibility period, previously published versions will remain available, but no new `MiniWord` compatibility package versions will be published.

## Incubation disclaimer

Apache Luovell is an effort undergoing incubation at The Apache Software Foundation (ASF), sponsored by the Apache Incubator. Incubation is required of all newly accepted projects until a further review indicates that the infrastructure, communications, and decision-making process have stabilized in a manner consistent with other successful ASF projects. While incubation status is not necessarily a reflection of the completeness or stability of the code, it does indicate that the project has yet to be fully endorsed by the ASF.
