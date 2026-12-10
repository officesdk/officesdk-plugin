// Ignore the active-tab quote that older DSH composers appended to ordinary requests.
export const userInstruction = text => (text ?? '').split(/^>\s*(?:编辑目标[：:]|Editing target:)/im)[0].trim();

const continueDeck = /继续|接着|续写|接上次|\b(?:resume|continue|carry on|pick up where)\b/i;
export function resumesPresentation(text) {
  return continueDeck.test(text) && !/(?:不要|不用|别|无需)\s*(?:继续|续写)|\b(?:do not|don't)\s+(?:resume|continue)\b/i.test(text);
}

export function newPresentationRequest(instruction) {
  const text = userInstruction(instruction);
  if (!/(?:pptx?\b|powerpoint|presentation\b|(?:slide\s*)?deck\b|演示[稿文]|幻灯片)/i.test(text) || resumesPresentation(text)) return false;
  const create = /(?:写|做|生成|制作|新建|创建|另做|另存).{0,60}(?:ppt|演示[稿文]|幻灯片)|\b(?:make|create|build|generate|draft|write|prepare|design)\b[^.!?\n]{0,110}\b(?:deck|presentation|powerpoint|pptx?)\b/i;
  const existing = /(?:改写|重写|续写|扩写|补写)(?:这|该)|(?:写|做|制作|生成)(?:好|完)?(?:这个|这份|这套|现有|原先的|之前的)|\b(?:finish|update|edit|rewrite) (?:this|that|the existing) (?:deck|presentation)\b/i;
  return create.test(text) && !existing.test(text);
}

export const usesPresentationSource = text => /根据|参考|基于|以.{0,20}为|当前(?:文档|文件|选区)|选中|附件|\b(?:based on|using|from|reference|attachment|selected|current document)\b/i.test(text);
