/** Text for the XML parts of Word, Excel and PowerPoint files. */

/**
 * Characters XML 1.0 has no way to write, escaped or not: most control characters and unpaired surrogates. One of
 * them, pasted with a name from another program, makes Office refuse the whole file, so they are left out.
 */
// eslint-disable-next-line no-control-regex
const NOT_XML = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g

/** Text between tags. */
export const xmlText = (value: string): string =>
  value.replace(NOT_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

/** A value inside double quotes; also right between tags. */
export const xmlValue = (value: string): string => xmlText(value).replace(/"/g, '&quot;')
