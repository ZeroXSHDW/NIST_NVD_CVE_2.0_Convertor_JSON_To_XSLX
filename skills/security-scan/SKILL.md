---
name: security-scan
description: Run AgentShield security scan against the project, generating findings and remediation plan.
origin: ECC
---

# Security Scan Skill

Run AgentShield security scan against the current project or a target path, then turn the findings into a prioritized remediation plan.

## When to Activate

- Before committing code or merging pull requests
- When reviewing project security posture
- As part of CI/CD pipeline for security gate enforcement
- When adding new agents, hooks, or MCP configurations
- Before deploying to production

## Core Concepts

This skill uses AgentShield to scan the project across multiple surfaces:

- **Agent surface**: Agent prompts, permissions, and configurations
- **Hook surface**: PreToolUse, PostToolUse, and other hooks
- **MCP surface**: Model Context Protocol servers and their transport/security
- **Secret surface**: Hardcoded secrets, API keys, tokens in configuration files
- **Executable surface**: Hooks with shell command execution

## Output Format

The scan returns:

1. **Security grade and score** (0-100)
2. **Counts by severity** (critical, high, medium, low)
3. **Counts by runtime confidence** (high, medium, low)
4. **Critical/high findings** with exact paths, severity, and remediation
5. **Lower-confidence findings** grouped separately (docs examples, templates, optional settings)
6. **Remediation order** - prioritized list of what to fix first
7. **Auto-fix applicability** - which findings are safe to auto-fix

## Usage

```bash
npx ecc-agentshield scan --path "." --format markdown
# or via the /security-scan command:
/security-scan [path] [--format text|json|markdown|html] [--min-severity low|medium|high|critical] [--fix]
```

## Code Examples

### Running the scan programmatically

```typescript
import { scan } from 'ecc-agentshield';

// Basic scan
const result = await scan({ path: '.' });

// Scan with filters
const result = await scan({
  path: '.',
  minSeverity: 'high',
  format: 'json'
});

// With auto-fix (only safe, auto-fixable findings)
const result = await scan({ path: '.', fix: true });
```

### Interpreting results

```typescript
const findings = result.findings;

 // Critical findings - must fix before production
 const critical = findings.filter(f => f.severity === 'critical');

 // Group by confidence level
 const highConfidence = findings.filter(f => f.confidence === 'high');
 const mediumConfidence = findings.filter(f => f.confidence === 'medium');

// Prioritize remediation
const prioritized = prioritizeBySeverityAndConfidence(findings);
```

## Anti-Patterns

- ❌ Ignoring medium/low findings entirely (they can accumulate)
- ❌ Auto-fixing findings without reviewing safety
- ❌ Running scan only once without iterative fixes
- ❌ Suppressing findings without proper justification
- ❌ Using `--fix` on findings marked as unsafe

## Best Practices

- ✅ Run scans before every commit/merge
- ✅ Review critical/high findings first, then medium
- ✅ Group lower-confidence findings separately (docs examples, templates)
- ✅ Only auto-fix findings explicitly marked as safe and auto-fixable
- ✅ Re-run scan after fixes to verify improvement
- ✅ Use `--min-severity` in CI to fail builds on critical/high findings
- ✅ Document any suppressed findings with justification
- ✅ Share scan results with team for collective security awareness

## Remediation Order

1. **Critical runtime findings** - hardcoded secrets, broad permissions, executable hooks with shell access
2. **High runtime findings** - broad agent permissions, MCP servers with unsafe transport, unpinned npx
3. **Medium runtime findings** - template examples without defenses, optional settings
4. **Low confidence findings** - docs examples, template examples, plugin manifests

## Related Skills

- `security-review` - Agent agent for vulnerability detection
- `tdd-workflow` - Test-driven development process
- `docker-patterns` - Container security best practices

## Example Output (Markdown)

```markdown
# Security Scan Report

## Grade: B (82/100)

### Severity Summary
- Critical: 2 | High: 5 | Medium: 8 | Low: 3

### Confidence Summary
- High: 6 | Medium: 9 | Low: 3

### Critical Findings (2)
| Path | Severity | Confidence | Issue |
|------|----------|------------|-------|
| `.opencode/hooks/pre-tool-use.json` | critical | high | Executable hook with shell command |
| `src/config.ts` | critical | high | Hardcoded API key |

### High Findings (5)
| Path | Severity | Confidence | Issue |
|------|----------|------------|-------|
| `agents/security-reviewer.md` | high | high | Broad agent permissions |

### Remediation Plan
1. Remove hardcoded API key from `src/config.ts` - use environment variable
2. Restrict hook permissions in `.opencode/hooks/pre-tool-use.json`
3. Pin npx versions in MCP configurations
...
```
```

## Remediation Checklist

- [ ] Review all critical findings first
- [ ] Verify auto-fix safety before applying --fix
- [ ] Re-run scan after fixes
- [ ] Update CI pipeline with appropriate gates
- [ ] Document any intentional suppressions
- [ ] Share findings with team