/**
 * Each installed program has its own copy of the editor page under its folder
 * (see office-home/). Leaving that folder would put the browser's address bar
 * on top of the window, so "home" is the start page of the same program.
 */
const EDITOR = /^\/(?:(documentos|hojas|presentaciones)\/)?editor(?:\.html)?\/?$/;

export const isEditorRoute = (pathname = location.pathname): boolean => EDITOR.test(pathname);

export const homePath = (pathname = location.pathname): string => {
  const program = EDITOR.exec(pathname)?.[1];
  return program ? `/${program}/` : '/';
};
