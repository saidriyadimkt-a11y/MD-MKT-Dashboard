export interface BranchLike {
  id: string;
  name: string;
}

/**
 * Permanent Business Rule:
 * "PT. Usaha Utama Bersaudara" / "Usaha Utama Bersaudara" / "Usaha Utaa Bersaudara"
 * ALWAYS aliases to canonical site/branch "UUB" across ALL menus & imports.
 */
export function isUsahaUtamaBersaudaraAlias(raw: string | null | undefined): boolean {
  const s = String(raw ?? '')
    .toLowerCase()
    .replace(/\b(pt|cv|ud|tbk|persero|outlet|cabang|toko|store|warehouse|gudang|dc)\b\.?/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) return false;
  if (s === 'uub') return true;
  if (/\busah[a]?\s+uta[a-z]*\s+bers[a-z]*\b/.test(s)) return true;
  if (s.includes('usaha utama') || s.includes('usaha utaa') || s.includes('usah utam')) return true;
  return false;
}

export function canonicalizeSiteName(raw: string | null | undefined): string {
  const trimmed = String(raw ?? '').trim();
  if (!trimmed) return '';
  if (isUsahaUtamaBersaudaraAlias(trimmed)) return 'UUB';
  return trimmed;
}

/**
 * Parses `selectedBranchId` which can be:
 * - `'all'` or empty -> returns `[]` (meaning all accessible branches)
 * - `'br-1'` -> returns `['br-1']`
 * - `'br-1,br-2,br-3'` -> returns `['br-1', 'br-2', 'br-3']`
 */
export function parseSelectedBranchIds(selectedBranchId: string | null | undefined): string[] {
  if (!selectedBranchId || selectedBranchId === 'all') return [];
  const seen = new Set<string>();
  const result: string[] = [];
  for (const raw of selectedBranchId.split(',')) {
    const trimmed = raw.trim();
    if (!trimmed || trimmed === 'all' || seen.has(trimmed)) continue;
    seen.add(trimmed);
    result.push(trimmed);
  }
  return result;
}

/**
 * Returns true when no specific subset is active (all accessible branches are selected).
 */
export function isAllBranchesSelected(selectedBranchId: string | null | undefined): boolean {
  return parseSelectedBranchIds(selectedBranchId).length === 0;
}

/**
 * Checks whether a single `branchId` matches the current multi-branch selection.
 */
export function matchesBranchFilter(
  branchId: string | null | undefined,
  selectedBranchId: string | null | undefined,
): boolean {
  const selectedIds = parseSelectedBranchIds(selectedBranchId);
  if (selectedIds.length === 0) return true;
  if (!branchId) return false;
  return selectedIds.includes(branchId);
}

/**
 * Filters an array of branch objects to those matching `selectedBranchId`.
 */
export function filterBranchesBySelection<T extends { id: string }>(
  branches: T[],
  selectedBranchId: string | null | undefined,
): T[] {
  const selectedIds = parseSelectedBranchIds(selectedBranchId);
  if (selectedIds.length === 0) return branches;
  const idSet = new Set(selectedIds);
  return branches.filter((b) => idSet.has(b.id));
}

/**
 * Encodes a list of checked branch IDs into the canonical `selectedBranchId` string.
 * - If empty or all accessible branches are selected, returns `'all'`.
 * - Otherwise returns a comma-separated string preserving accessible branch order.
 */
export function encodeSelectedBranchIds(
  selectedIds: string[],
  accessibleBranchIds: string[],
): string {
  if (accessibleBranchIds.length === 0) return 'all';
  const validSet = new Set(accessibleBranchIds);
  const selectedSet = new Set(selectedIds.filter((id) => validSet.has(id)));
  if (selectedSet.size === 0 || selectedSet.size >= accessibleBranchIds.length) {
    return 'all';
  }
  return accessibleBranchIds.filter((id) => selectedSet.has(id)).join(',');
}

/**
 * Clamps a `selectedBranchId` string to the user's accessible branch list.
 * If the user only has access to 1 branch, locks selection to that single branch ID.
 */
export function clampSelectedBranchFilter(
  selectedBranchId: string | null | undefined,
  accessibleBranchIds: string[],
): string {
  if (accessibleBranchIds.length === 0) return 'all';
  if (accessibleBranchIds.length === 1) return accessibleBranchIds[0];
  const parsed = parseSelectedBranchIds(selectedBranchId);
  if (parsed.length === 0) return 'all';
  return encodeSelectedBranchIds(parsed, accessibleBranchIds);
}

/**
 * Formats a human-readable label for the selected branch(es).
 */
export function formatBranchSelectionLabel(
  branches: BranchLike[],
  selectedBranchId: string | null | undefined,
  options?: { allLabel?: string; compact?: boolean; maxNames?: number },
): string {
  const allLabel = options?.allLabel ?? 'Semua Toko';
  const matched = filterBranchesBySelection(branches, selectedBranchId);
  const parsed = parseSelectedBranchIds(selectedBranchId);

  if (parsed.length === 0 || (branches.length > 0 && matched.length >= branches.length)) {
    return allLabel;
  }
  if (matched.length === 0) {
    return allLabel;
  }
  if (matched.length === 1) {
    return matched[0].name;
  }
  if (options?.compact) {
    return `${matched.length} Toko`;
  }
  const maxNames = options?.maxNames ?? 3;
  if (matched.length <= maxNames) {
    return matched.map((b) => b.name).join(', ');
  }
  return `${matched
    .slice(0, maxNames)
    .map((b) => b.name)
    .join(', ')} (+${matched.length - maxNames})`;
}

/**
 * Returns the first selected branch ID (for single-branch contexts like upload defaults).
 */
export function getFirstSelectedBranchId(
  selectedBranchId: string | null | undefined,
  branches: BranchLike[],
): string {
  const parsed = parseSelectedBranchIds(selectedBranchId);
  if (parsed.length > 0) {
    const valid = parsed.find((id) => branches.some((b) => b.id === id));
    if (valid) return valid;
  }
  return branches[0]?.id ?? '';
}
