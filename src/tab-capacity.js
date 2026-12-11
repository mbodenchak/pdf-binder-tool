// A physical divider and a document are different things. Only zero-page
// sections at the end may be treated as spare capacity. Never compact gaps.
export function populatedSourceSections(sections) {
  let end = sections.length;
  while (end && sections[end - 1].pageIndexes.length === 0) end--;
  if (!end) throw new Error('No populated document sections were detected. Verify the source tab markers.');
  const populated = sections.slice(0, end);
  const empty = populated.find(s => !s.pageIndexes.length);
  if (empty) throw new Error(`Interior empty TAB ${empty.originalTabNumber ?? empty.originalPosition} — verify the source binder before editing. Only trailing empty tabs are treated as placeholders.`);
  return populated;
}

// Split already omits empty content ranges. Verify that every populated
// section is attached to its actual original divider, without interior gaps.
export function trailingSplitTabCount(sections, tabIndexes) {
  const tabs = [...tabIndexes].sort((a,b) => a-b);
  if (!sections.length || sections.length > tabs.length || sections.some((s,i) => s.tabIndex !== tabs[i])) {
    throw new Error('Original metadata recovery requires one populated document per leading divider. An interior empty tab or an extra split boundary requires manual review.');
  }
  return tabs.length - sections.length;
}

export function remainingTabAssets(tabs, finalCount, preserve = true) {
  if (!Number.isInteger(finalCount) || finalCount < 0) throw new Error('Invalid final document count.');
  return preserve ? tabs.slice(finalCount) : [];
}

export function capacitySummary(tabs, documentCount) {
  const spare = Math.max(0, tabs.length - documentCount);
  return `${documentCount} document(s), ${tabs.length} physical tab(s), ${spare} trailing placeholder(s)`;
}

export function capacityMetadata(tabs, originalCount, finalCount, preserve = true) {
  const unused = remainingTabAssets(tabs, finalCount, preserve);
  return { originalDocumentCount: originalCount, originalPhysicalTabCount: tabs.length,
    originalPlaceholderCount: Math.max(0, tabs.length-originalCount), finalDocumentCount:finalCount,
    outputPhysicalTabCount: finalCount + unused.length, unusedPlaceholderCount: unused.length,
    preserveUnusedTabs: preserve, placeholders: unused.map(t=>({ position:t.position, label:t.label,
      originalTabNumber:t.originalTabNumber ?? t.detectedNumber ?? t.position, sourceTabPage:t.pageIndex+1 })) };
}

// Copy source divider pages unchanged. No content record, index destination,
// or OCR transformation is created for an empty tab.
export async function appendUnusedTabs({tabs, finalCount, preserve, append, pageCount, bookmarks, createBookmarks, capacity}) {
  const unused = remainingTabAssets(tabs, finalCount, preserve);
  for (const [i,tab] of unused.entries()) {
    const start = pageCount();
    await append(tab.pageIndex);
    if (pageCount() !== start+1) throw new Error(`Could not copy placeholder ${tab.label}.`);
    if (createBookmarks) bookmarks.push({title:tab.label,pageIndex:start});
    if (capacity?.placeholders?.[i]) capacity.placeholders[i].outputTabPage=start+1;
  }
  return unused.length;
}
