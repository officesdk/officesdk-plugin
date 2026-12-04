import {readFileSync} from 'node:fs';

function loadIcons(location) {
  const icons = {};
  for (const format of ['docx', 'xlsx', 'pptx']) {
    const asset = new URL(`../web/suite-icons/${location}/${format}.png`, import.meta.url);
    icons[format] = 'data:image/png;base64,' + readFileSync(asset).toString('base64');
  }
  return Object.freeze(icons);
}

export const titleIcons = loadIcons('title');
export const cardIcons = loadIcons('card');
