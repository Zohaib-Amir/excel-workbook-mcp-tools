import * as z from 'zod/v4';

export const cellSchema = z.union([z.string(), z.number(), z.boolean(), z.null()]);
export const tableArg = z.string().describe('Excel table name, e.g. "SimulatedCargoes"');

/** A tool result whose text content is the JSON of its structuredContent. */
export function ok<T extends Record<string, unknown>>(data: T) {
  return { content: [{ type: 'text' as const, text: JSON.stringify(data) }], structuredContent: data };
}

export function fail(message: string) {
  return { isError: true, content: [{ type: 'text' as const, text: message }] };
}

export function columnIndex(headers: string[], name: string): number {
  const index = headers.indexOf(name);
  if (index < 0) throw new Error(`Unknown column "${name}". Columns: ${headers.join(', ')}`);
  return index;
}
