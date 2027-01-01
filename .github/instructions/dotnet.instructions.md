---
applyTo: "**/*.cs,**/*.csproj,**/*.fs,**/*.fsproj"
---
# .NET implementation rules

- Preserve public APIs, parser dispatch and output semantics. Follow local C#/F# style; avoid unrelated refactoring.
- ToxyFramework targets netstandard2.0/2.1, net8.0 and net10.0 (C# 10). Preserve all targets; use .NET 10 SDK for full builds.
- Verify ParserFactory mappings and actual interfaces; legacy DOC parsers are excluded from compilation.
- Check file-path and stream behavior, encoding, culture, resource ownership and F# metadata compatibility where relevant.
- Treat input documents as untrusted; prevent unsafe XML processing, archive traversal, excessive allocations and unbounded recursion.
- Obtain maintainer approval for breaking changes, major refactors or new dependencies; respect licenses.
