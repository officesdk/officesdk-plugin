import docx from './icons/title/docx.png';
import xlsx from './icons/title/xlsx.png';
import pptx from './icons/title/pptx.png';
const icons = {docx, xlsx, pptx};
export const fileTabIcon = file => icons[file.name.split('.').pop().toLowerCase()];
