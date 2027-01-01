---
applyTo: "Toxy.Test/**/*.cs,Toxy.TypeProvider.Tests/**/*.fs"
---
# Test rules

- Use NUnit in Toxy.Test and xUnit in Toxy.TypeProvider.Tests; follow existing conventions.
- Reproduce bugs with failing regression tests where feasible; test public parser behavior using representative fixtures in Toxy.Test/testdata.
- Cover malformed inputs, encoding, stream ownership and unsupported formats when relevant.
- Never weaken existing assertions or remove tests merely to make a change pass.
- Run focused tests, then full solution build/tests for code changes; report actual results and blocked checks.
