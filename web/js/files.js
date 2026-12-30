export const PDF = 'application/pdf';

export const TYPES = {
  word: { ext: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  cell: { ext: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  slide: { ext: 'pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
  pdf: { ext: 'pdf', mime: PDF },
};

export function typeOfName(name) {
  const lower = name.toLowerCase();
  return Object.keys(TYPES).find((type) => lower.endsWith(`.${TYPES[type].ext}`)) ?? null;
}

export function baseName(name) {
  return name.replace(/\.[a-z]{3,4}$/i, '');
}

const clean = (name) => name.replace(/[\\/:*?"<>|\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim();

/** A file name for this type of document that every phone storage accepts. */
export function safeName(name, type) {
  const base = typeOfName(name) === type ? baseName(name) : name;
  return `${clean(base)}.${TYPES[type].ext}`;
}

/** @param {string} name  of the document, without an ending */
export const pdfName = (name) => `${clean(name)}.pdf`;
