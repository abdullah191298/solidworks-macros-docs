# 34 - Performance, Large Assemblies, and Reliability

## Purpose
Design macros that remain usable on large assemblies/drawings and production datasets.

## Performance Symptoms
- SOLIDWORKS freezes for long periods
- macro takes minutes/hours on large assemblies
- excessive rebuilds/repaints
- memory growth during batch runs

## Main Performance Rules
1. **Avoid selection-based automation** when traversal is possible.
2. **Minimize UI work** (Activate, Select, Zoom, repaint) in loops.
3. **Reduce model open/rebuild/save operations**.
4. **Process only what is needed** (filter by type/name/state).
5. **Log progress** instead of modal popups.

## Practical Techniques
- Use `GetComponents`/feature traversal instead of selecting each item.
- Cache values (paths, config names, property managers).
- Batch file operations with per-file open/close.
- Avoid repeated string conversions in tight loops.
- In very large tasks, split into phases (scan -> report -> apply).

## Large Assembly Considerations
- `GetModelDoc2()` may fail for lightweight/unresolved components.
- Traversing all subcomponents can be expensive.
- Opening all component documents is costly; avoid unless required.
- Test with real production-size assemblies.

## Reliability Patterns
- Per-item error handling (continue on non-fatal error).
- Timeouts/limits for risky loops (safety guards).
- Progress log every N items.
- Dry-run mode for destructive operations.

## Measurement
- Record start/end timestamps.
- Count processed/succeeded/failed items.
- Track file sizes/component counts for benchmark cases.

## Common Mistakes
- `Debug.Print`/UI updates on every tiny step in huge loops
- Rebuilding after every minor change unnecessarily
- Opening same referenced model repeatedly
- No progress visibility (looks frozen)

## Version Notes (2014-Now)
- Performance APIs/options may differ by version.
- Test on target SW version and hardware profile used by company.

## Checklist
- [ ] Selection/UI calls minimized
- [ ] Filters applied early
- [ ] Per-item logging enabled
- [ ] Dry-run available for risky actions
- [ ] Benchmarked on realistic large assembly
- [ ] Failure handling does not stop whole batch unnecessarily

## Sources
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/
- Codestack/SOLIDWORKS forum performance discussions (verify against official API behavior)

## Related Files
- `20-batch-processing-and-file-automation.md`
- `26-assemblies-components-traversal.md`
- `18-error-handling-logging-and-diagnostics.md`
- `19-testing-qa-and-regression-for-macros.md`