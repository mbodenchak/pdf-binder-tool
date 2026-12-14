import {indexDateKey} from './build-reconciliation.js';
import {normalizeEmailRecord,normalizeEmailMetadata} from './email-metadata.js';
export async function detectIndexPage(page, pageIndex) {
  const textContent = await page.getTextContent();
  const items = textContent.items
    .map(normalizeIndexTextItem)
    .filter(Boolean);

  const pageView = page.view || [0, 0, 612, 792];
  const pageX0 = Number(pageView[0]) || 0;
  const pageY0 = Number(pageView[1]) || 0;
  const pageX1 = Number(pageView[2]) || 612;
  const pageY1 = Number(pageView[3]) || 792;
  const pageWidth = Math.max(1, pageX1 - pageX0);

  const descriptionHeader = items.find((item) => normalizeIndexText(item.str) === 'description');
  const dateHeader = items.find((item) => normalizeIndexText(item.str) === 'date');
  const noHeader = items.find((item) => ['no', 'no.'].includes(normalizeIndexText(item.str)));
  const headerY = descriptionHeader?.y ?? noHeader?.y ?? dateHeader?.y ?? null;

  let numberItems = items
    .map((item) => ({ item, number: parseIndexRowNumber(item.str) }))
    .filter(({ item, number }) => Number.isInteger(number)
      && number > 0
      && number < 1000
      && item.x < pageX0 + pageWidth * 0.24
      && (headerY == null || item.y < headerY - 2));

  // Numeric text can legitimately begin a Description (for example, "504 Plan").
  // A broad left-page cutoff alone can therefore create a fake index row. Infer the
  // actual number-column x track from the densest cluster of numeric candidates and
  // keep only candidates aligned with that track. This tolerates the few-point shift
  // between one- and two-digit right-aligned row numbers while rejecting numbers in
  // the Description column.
  if (numberItems.length >= 2) {
    const clusterTolerance = Math.max(12, pageWidth * 0.025);
    const candidatesByDensity = numberItems.map((candidate) => {
      const cluster = numberItems.filter((other) => Math.abs(other.item.x - candidate.item.x) <= clusterTolerance);
      const xs = cluster.map((entry) => entry.item.x).sort((a, b) => a - b);
      const center = xs[Math.floor(xs.length / 2)];
      return { candidate, cluster, center };
    }).sort((a, b) => b.cluster.length - a.cluster.length || a.center - b.center);

    const numberColumn = candidatesByDensity[0];
    const keepTolerance = Math.max(18, pageWidth * 0.035);
    numberItems = numberItems.filter((candidate) => Math.abs(candidate.item.x - numberColumn.center) <= keepTolerance);
  }

  numberItems.sort((a, b) => b.item.y - a.item.y || a.item.x - b.item.x);

  // Keep only one visible number marker per row number/page location.
  numberItems = numberItems.filter((candidate, index, list) => !list.slice(0, index).some((prior) => (
    prior.number === candidate.number && Math.abs(prior.item.y - candidate.item.y) < 4
  )));

  if (!numberItems.length) return {rows:[], leading:null, pageIndex};

  let existingLinks = [];
  try {
    const annotations = await page.getAnnotations({ intent: 'any' });
    existingLinks = annotations
      .filter((annotation) => annotation?.subtype === 'Link' && Array.isArray(annotation.rect) && annotation.rect.length === 4)
      .map((annotation) => ({ rect: normalizePdfRect(annotation.rect) }))
      .filter((annotation) => annotation.rect);
  } catch (error) {
    console.warn(`Could not inspect existing index links on page ${pageIndex + 1}.`, error);
  }

  const dateCandidates=items.filter(item=>looksLikeIndexDate(item.str)&&item.x>pageX0+pageWidth*.62);
  const dateLikeItems=items.filter(item=>dateCandidates.includes(item)||(/^@(?:\s*\d|$)/.test(item.str)&&dateCandidates.some(d=>Math.abs(d.x-item.x)<32&&Math.abs(d.y-item.y)<35)));
  const dateLeft = dateLikeItems.length
    ? Math.min(...dateLikeItems.map((item) => item.x))
    : dateHeader
      ? dateHeader.x - pageWidth * 0.025
      : pageX0 + pageWidth * 0.79;

  // In top-aligned tables the row number marks the FIRST line, not the
  // midpoint. Use the next number's first-line boundary, keeping wrapped
  // descriptions and timestamps together. Fall back to centered geometry
  // when the numbered markers are not consistently near first-line dates.
  const primaryDates=items.filter(i=>looksLikeIndexDate(i.str)&&i.x>=dateLeft-4);
  const h=numberItems.map(n=>n.item.height).sort((a,b)=>a-b)[Math.floor(numberItems.length/2)]||10;
  const before=Math.max(5,h*0.55);
  const topAligned=numberItems.length>=2&&numberItems.filter((n,i)=>primaryDates.some(d=>d.y<=n.item.y+before&&d.y>=n.item.y-h*1.1&&(i===numberItems.length-1||d.y>numberItems[i+1].item.y+before))).length>=Math.ceil(numberItems.length*.8);
  // A page can start with a row continued from the preceding page.
  const leadingItems=headerY==null?items.filter(i=>i.y>numberItems[0].item.y+before&&i.x>numberItems[0].item.x+numberItems[0].item.width+8&&i.y<numberItems[0].item.y+Math.max(65,h*5)):[];
  function extract(useTop) {
  const rows = [];
  numberItems.forEach((candidate, index) => {
    const currentY = candidate.item.y;
    const previousY = index > 0 ? numberItems[index - 1].item.y : null;
    const nextY = index < numberItems.length - 1 ? numberItems[index + 1].item.y : null;

    let upper = previousY != null
      ? (previousY + currentY) / 2
      : headerY != null
        ? (headerY + currentY) / 2
        : currentY + Math.max(candidate.item.height * 1.4, 12);
    let lower = nextY != null
      ? (currentY + nextY) / 2
      : currentY - Math.max(previousY != null ? (previousY - currentY) / 2 : 12, candidate.item.height * 1.4, 12);

    if(useTop){
      upper=currentY+before;
      lower=nextY!=null?nextY+before:currentY-Math.max(65,h*5);
    }
    upper = Math.min(pageY1, upper);
    lower = Math.max(pageY0, lower);

    const rowItems = items.filter((item) => item.y <= upper && item.y > lower);
    const descriptionItems = rowItems.filter((item) => (
      item.x > candidate.item.x + Math.max(candidate.item.width, 8) + 8
      && item.x < dateLeft - 4
      
    ));
    const dateItems = rowItems.filter((item) => item.x >= dateLeft - 4 && item.x <= pageX1);

    const description = joinIndexTextItems(descriptionItems);
    const date = joinIndexTextItems(dateItems);
    if (!description) return;

    // For an index with no usable existing link annotation, size the clickable
    // rectangle to the actual Description text rather than the full table cell.
    // PDF.js text-item y coordinates are baselines, so add modest ascent/descent
    // allowances plus a small click-friendly padding around the union of all
    // Description fragments in this row.
    const horizontalPadding = 5;
    const verticalPadding = 2.5;
    const textLeft = descriptionItems.length
      ? Math.min(...descriptionItems.map((item) => item.x))
      : candidate.item.x + 24;
    const textRight = descriptionItems.length
      ? Math.max(...descriptionItems.map((item) => item.x + Math.max(item.width, 1)))
      : textLeft + 20;
    const textBottom = descriptionItems.length
      ? Math.min(...descriptionItems.map((item) => item.y - item.height * 0.28))
      : lower + 1;
    const textTop = descriptionItems.length
      ? Math.max(...descriptionItems.map((item) => item.y + item.height * 0.82))
      : upper - 1;

    const descriptionLeft = Math.max(pageX0, textLeft - horizontalPadding);
    const descriptionRight = Math.min(
      pageX1,
      dateLeft - 4,
      Math.max(descriptionLeft + 20, textRight + horizontalPadding),
    );
    const descriptionBottom = Math.max(lower + 0.5, textBottom - verticalPadding);
    const descriptionTop = Math.min(upper - 0.5, textTop + verticalPadding);
    let rect = normalizePdfRect([
      descriptionLeft,
      descriptionBottom,
      descriptionRight,
      descriptionTop,
    ]);
    let rectSource = 'text-bounds';

    const linkMatch = existingLinks
      .map((link) => ({
        link,
        distance: Math.abs(((link.rect[1] + link.rect[3]) / 2) - currentY),
        overlaps: link.rect[3] >= lower && link.rect[1] <= upper,
      }))
      .filter((match) => match.overlaps)
      .sort((a, b) => a.distance - b.distance)[0];

    if (linkMatch?.link?.rect) {
      rect = linkMatch.link.rect;
      rectSource = 'existing-link';
    }

    if (!rect) return;
    rows.push({
      number: candidate.number,
      pageIndex,
      description,
      date,
      rect,
      rectSource,
      nearBottom:currentY-pageY0<115,
      upperY:upper,
    });
  });

  return rows;
  }
  const centered=extract(false), top=topAligned?extract(true):centered;
  const score=rows=>rows.reduce((sum,r)=>{const n=normalizeEmailMetadata(r.description,r.date);return sum+(indexDateKey(n.date)&&!n.issue?10:0)+(r.description?1:0);},0);
  // Date-cell completeness is a strong discriminator when a vertically
  // centered number would otherwise put the next row's date in the prior row.
  const rows=score(top)>=score(centered)?top:centered;
  const orphan=leadingItems.filter(i=>i.y>(rows[0]?.upperY??Infinity));
  const leading={description:joinIndexTextItems(orphan.filter(i=>i.x<dateLeft-4)),date:joinIndexTextItems(orphan.filter(i=>i.x>=dateLeft-4))};
  rows.forEach(r=>delete r.upperY);
  return {rows,leading:leading.description||leading.date?leading:null,pageIndex};
}

function normalizeIndexTextItem(item) {
  const str = String(item?.str || '').trim();
  const transform = item?.transform;
  if (!str || !Array.isArray(transform) || transform.length < 6) return null;
  const x = Number(transform[4]);
  const y = Number(transform[5]);
  if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
  const width = Number.isFinite(Number(item.width)) ? Math.abs(Number(item.width)) : 0;
  const heightCandidates = [
    Number(item.height),
    Math.hypot(Number(transform[0]) || 0, Number(transform[1]) || 0),
    Math.hypot(Number(transform[2]) || 0, Number(transform[3]) || 0),
  ].filter((value) => Number.isFinite(value) && value > 0);
  const height = heightCandidates.length ? Math.max(...heightCandidates) : 10;
  return { str, x, y, width, height };
}

function parseIndexRowNumber(value) {
  const match = String(value || '').trim().match(/^(\d{1,3})\s*[.)]?$/);
  if (!match) return null;
  return Number(match[1]);
}

function looksLikeIndexDate(value) {
  const text = String(value || '').trim();
  return /^(?:19(?:0[1-9]|[1-9]\d)|20\d{2})$/.test(text) || /^\d{1,2}\/\d{4}$/.test(text)
    || /^undated$/i.test(text)
    || /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(text)
    || /^\d{4}\s*[-–]\s*\d{4}$/.test(text)
    || /^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}$/.test(text);
}

function normalizeIndexText(value) {
  return String(value || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function joinIndexTextItems(items) {
  const ordered=[...items].sort((a,b)=>b.y-a.y||a.x-b.x);
  // Associate a superscript ordinal with the adjacent digit on its baseline.
  const supers=new Map();
  for(const item of ordered){if(!/^(st|nd|rd|th)$/i.test(item.str))continue;
    const base=ordered.find(x=>/^\d+$/.test(x.str)&&Math.abs(x.x+x.width-item.x)<3&&item.y>x.y&&item.y-x.y<x.height);
    if(base)supers.set(item,base);
  }
  const lines=[];
  for(const item of ordered){if(supers.has(item))continue;let line=lines.find(l=>Math.abs(l.y-item.y)<=3.2);if(!line){line={y:item.y,items:[]};lines.push(line);}line.items.push(item);}
  return lines.sort((a,b)=>b.y-a.y).map(l=>l.items.sort((a,b)=>a.x-b.x).map(i=>i.str+([...supers].find(([,b])=>b===i)?.[0].str||'')).join(' ')).join(' ').replace(/\s+/g,' ').trim();
}

function normalizePdfRect(rect) {
  if (!Array.isArray(rect) || rect.length !== 4) return null;
  const values = rect.map(Number);
  if (values.some((value) => !Number.isFinite(value))) return null;
  return [
    Math.min(values[0], values[2]),
    Math.min(values[1], values[3]),
    Math.max(values[0], values[2]),
    Math.max(values[1], values[3]),
  ];
}

// Read the whole index before normalizing timestamps, including a continued
// row at the beginning of the next page. Never treat the continuation as a
// new document or silently attach ambiguous text.
export async function detectIndexRows(pdf,pageIndexes){
  const rows=[];
  for(const pageIndex of pageIndexes){
    const page=await detectIndexPage(await pdf.getPage(pageIndex+1),pageIndex);
    const previous=rows.at(-1),first=page.rows[0];
    if(page.leading&&previous&&first&&previous.pageIndex+1===pageIndex&&previous.number+1===first.number){
      const d=previous.description||'', open=(d.match(/\[/g)||[]).length>(d.match(/\]/g)||[]).length||(d.match(/\(/g)||[]).length>(d.match(/\)/g)||[]).length;
      if(previous.nearBottom&&(open||/[,;–-]$/.test(d)||(!previous.date&&page.leading.date)||(/^@\s*\d/.test(page.leading.date)&&/^Email\b/i.test(d)))){
        previous.description=[previous.description,page.leading.description].filter(Boolean).join(' ');
        previous.date=[previous.date,page.leading.date].filter(Boolean).join(' ');
        previous.continuationPageIndexes=[...(previous.continuationPageIndexes||[]),pageIndex];
      }else if(previous.nearBottom){
        previous.parseIssue='Possible cross-page row continuation; review original index.';
        first.parseIssue='Unassigned text precedes this row; review original index.';
      }
    }
    rows.push(...page.rows);
  }
  return rows.map(row=>normalizeEmailRecord(row));
}
export function indexSourcePages(rows){return [...new Set(rows.flatMap(r=>[r.pageIndex,...(r.continuationPageIndexes||[])]))].sort((a,b)=>a-b);}
