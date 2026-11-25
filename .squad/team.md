# Squad Team

> Extension.FolderToSolutionFolder

## Coordinator

| Name | Role | Notes |
|------|------|-------|
| Squad | Coordinator | Routes work, enforces handoffs and reviewer gates. |

## Members

| Name | Role | Charter | Status |
|------|------|---------|--------|
| Lead | Lead | .squad/agents/lead/charter.md | Active |
| Extension Engineer | Visual Studio Extension Engineer | .squad/agents/extension-engineer/charter.md | Active |
| .NET Engineer | .NET Engineer | .squad/agents/dotnet-engineer/charter.md | Active |
| Tester | Tester | .squad/agents/tester/charter.md | Active |
| Docs | Documentation Engineer | .squad/agents/docs/charter.md | Active |
| Scribe | Durable Decision Merger | .squad/agents/scribe/charter.md | 📋 Scribe |
| Ralph | Work Monitor | .squad/agents/ralph/charter.md | 🔄 Ralph |
| Rai | RAI Reviewer | .squad/agents/rai/charter.md | 🛡️ RAI |
| Fact Checker | Fact Checker | .squad/agents/fact-checker/charter.md | 🔍 Verifier |


## Coding Agent

<!-- copilot-auto-assign: false -->

| Name | Role | Charter | Status |
|------|------|---------|--------|
| @copilot | Coding Agent | — | 🤖 Coding Agent |

### Capabilities

**🟢 Good fit — auto-route when enabled:**
- Bug fixes with clear reproduction steps
- Test coverage (adding missing tests, fixing flaky tests)
- Lint/format fixes and code style cleanup
- Dependency updates and version bumps
- Small isolated features with clear specs
- Boilerplate/scaffolding generation
- Documentation fixes and README updates

**🟡 Needs review — route to @copilot but flag for squad member PR review:**
- Medium features with clear specs and acceptance criteria
- Refactoring with existing test coverage
- API endpoint additions following established patterns
- Migration scripts with well-defined schemas

**🔴 Not suitable — route to squad member instead:**
- Architecture decisions and system design
- Multi-system integration requiring coordination
- Ambiguous requirements needing clarification
- Security-critical changes (auth, encryption, access control)
- Performance-critical paths requiring benchmarking
- Changes requiring cross-team discussion

## Project Context

- **Project:** Extension.FolderToSolutionFolder
- **Created:** 2026-11-25
- **Requested by:** Cecilia Wirén
- **Stack:** C# Visual Studio VSIX extension using the Visual Studio SDK and .NET Framework.
- **Purpose:** Create solution folders from selected filesystem folders without moving files.
- **Current task context:** Update the legacy extension so it installs and runs on the latest Visual Studio release.
