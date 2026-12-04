export function updateDeckProgress(item, name, args, result) {
  if (!args.path || !name.startsWith('presentation_') || !result || result.error) return null;
  item.deckProgress ??= new Map();
  if (name === 'presentation_create' && result.created && result.generating) {
    item.deckProgress.set(args.path, result.deck.slides.map((slide, index) => ({index:index+1,id:slide.id,complete:false})));
  }
  const pages = item.deckProgress.get(args.path);
  if (!pages) return null;
  if (name === 'presentation_edit' && result.applied > 0 && !result.pendingReview) {
    const touched = new Set((args.operations || []).map(op => op.slideId).filter(Boolean));
    const finished = args.completedSlideIds || [...touched];
    for (const page of pages) {
      if (touched.has(page.id) && finished.includes(page.id)) page.complete = true;
    }
  }
  const remaining = pages.filter(page => !page.complete).map(page => page.id);
  return {completed:pages.length-remaining.length,total:pages.length,remaining,
    ...(remaining.length ? {next:'Write the content of each remaining slide with presentation_edit, using slideId and shapeId from the deck. After all slides are complete, call presentation_save.'} : {})};
}
