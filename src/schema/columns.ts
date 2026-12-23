/**
 * Text columns (`page.columns`): what they mean on a page, whether they fit it, and the
 * nearest that do. The validator, the repairer, the writer and the reader all ask here,
 * so a hostile file and a hostile agent end up with the same document. Mirrors the
 * column helpers of PHP `Schema\Schema`.
 */
import { isPlainObject, phpRound } from "../util";
import { Schema } from "./schema";

type Columns = Record<string, unknown>;

export const isFiniteNumber = (v: unknown): v is number => typeof v === "number" && Number.isFinite(v);

const tw = (pt: unknown): number => phpRound(Number(pt) * 20);
const sum = (list: number[]): number => list.reduce((a, b) => a + b, 0);

/** The text width of a stretch's page, in points: the page width less the side margins. */
export function textWidth(doc: unknown): number {
  const m = Schema.pageMargins(doc);
  return Schema.pageSize(doc)[0] - m.left - m.right;
}

/** The same in twips, rounded as the writer rounds it, so what validates is written unscaled. */
export function textTwips(doc: unknown): number {
  const m = Schema.pageMargins(doc);
  return tw(Schema.pageSize(doc)[0]) - tw(m.left) - tw(m.right);
}

/** Points to twips, or null for a value no twip count can hold. */
function twipsOf(pt: number): number | null {
  return Number.isFinite(pt) && Math.abs(pt) < 1e12 ? tw(pt) : null;
}

/** The column count a `columns` value means: 1 for none, or for anything that is not a valid count. */
export function columnCount(columns: unknown): number {
  const count = isPlainObject(columns) ? columns.count : null;
  return Number.isInteger(count) && count >= 1 && count <= Schema.MAX_COLUMNS ? (count as number) : 1;
}

const listOf = (value: unknown, count: number): number[] | null => (Array.isArray(value) && value.length === count ? value.map(Number) : null);

/** Every column's width and every gap, in points, for a `columns` object whose shape is valid. */
export function columnGeometry(columns: Columns, width: number): { widths: number[]; spaces: number[] } {
  const count = columnCount(columns);
  if (count === 1) return { widths: [width], spaces: [] };
  const space = isFiniteNumber(columns.space) ? columns.space : Schema.COLUMN_SPACE_DEFAULT;
  const spaces = listOf(columns.spaces, count - 1) ?? new Array<number>(count - 1).fill(space);
  return { widths: listOf(columns.widths, count) ?? new Array<number>(count).fill((width - sum(spaces)) / count), spaces };
}

/**
 * Whether a valid-shaped `columns` object fits a text width in twips: every column at
 * least `MIN_COLUMN_WIDTH`, and the columns and gaps, each rounded to the twip, no wider
 * than the text. No slack: a total one twip over could only be written by scaling it.
 */
export function columnsFit(columns: Columns, width: number): boolean {
  const count = columnCount(columns);
  if (count === 1) return true;
  const g = columnGeometry(columns, width / 20);
  const gaps = g.spaces.map(twipsOf);
  if (gaps.includes(null)) return false;
  const total = sum(gaps as number[]);
  const min = Schema.MIN_COLUMN_WIDTH * 20;
  if (listOf(columns.widths, count) === null) {
    // Equal columns: Word divides what the gaps leave.
    return Math.trunc(Math.max(0, width - total) / count) >= min && total + count * min <= width;
  }
  const widths = g.widths.map(twipsOf);
  return widths.every((w) => w !== null && w >= min) && total + sum(widths as number[]) <= width;
}

/**
 * The nearest columns that fit: unequal widths become equal ones; then the gap shrinks to
 * what is left once every column is `MIN_COLUMN_WIDTH`; then, with no gap, as many columns
 * as the width holds. The same object back when it already fits.
 */
export function fitColumns(given: Columns, width: number): Columns {
  if (columnsFit(given, width)) return given;
  const { widths: _widths, spaces, ...columns } = given;
  if (Array.isArray(spaces)) {
    const space = Math.min(...spaces.map(Number));
    if (space !== Schema.COLUMN_SPACE_DEFAULT) columns.space = space;
  }
  if (columnsFit(columns, width)) return columns;
  const count = columnCount(columns);
  const min = Schema.MIN_COLUMN_WIDTH * 20;
  const room = width - count * min;
  if (count > 1 && room >= 0) return { ...columns, space: Math.trunc(room / (count - 1)) / 20 };
  const fits = Math.trunc(Math.max(0, width) / min);
  if (fits < 2) return { count: 1 };
  const out: Columns = { count: Math.min(fits, Schema.MAX_COLUMNS), space: 0 };
  if (columns.separator === true) out.separator = true;
  return out;
}

/**
 * The width, in twips, a table, chart or image lays itself out against: the section's text
 * width, or with columns the NARROWEST column, since a block may land in any of them.
 */
export function columnTextTwips(columns: unknown, width: number): number {
  const count = columnCount(columns);
  if (!isPlainObject(columns) || count === 1) return width;
  const widths = listOf(columns.widths, count);
  if (widths !== null) return Math.max(1, Math.min(...widths.map(tw)));
  const gaps = sum(columnGeometry(columns, width / 20).spaces.map(tw));
  return Math.max(1, Math.trunc(Math.max(0, width - gaps) / count));
}
