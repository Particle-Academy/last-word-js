import { append, isPlainObject } from "../util";
import { Schema } from "./schema";
import type { ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** The checks the validator, tracked changes and the reader share, so each holds a value to the same rule. */

export function err(path: string, message: string): ValidationError {
  return { path, message };
}

export const HEX = /^#[0-9a-fA-F]{6}$/;
export const BORDER_STYLES: readonly string[] = Schema.BORDER_STYLES;
export const BOX_EDGES = ["top", "right", "bottom", "left"];
export const TABLE_EDGES = [...BOX_EDGES, "insideH", "insideV"];

export function isNum(v: Any): boolean {
  return typeof v === "number" && Number.isFinite(v);
}

/** A finite number, or absent. */
export function checkNumber(value: Any, path: string, label: string, positive = false): ValidationError[] {
  if (value === undefined) return [];
  if (!isNum(value) || (positive && value <= 0)) {
    return [err(path, `${label} must be a ${positive ? "positive " : ""}number of points.`)];
  }
  return [];
}

export function checkBoolean(value: Any, path: string, label: string): ValidationError[] {
  return value === undefined || typeof value === "boolean" ? [] : [err(path, `${label} must be a boolean.`)];
}

export function checkHex(value: Any, path: string, label: string): ValidationError[] {
  return value === undefined || (typeof value === "string" && HEX.test(value))
    ? []
    : [err(path, `${label} must be a #RRGGBB hex string.`)];
}

export function checkEnum(value: Any, path: string, label: string, allowed: readonly string[]): ValidationError[] {
  return value === undefined || (typeof value === "string" && allowed.includes(value))
    ? []
    : [err(path, `${label} must be one of ${allowed.join(", ")}.`)];
}

/** `{ top?, right?, bottom?, left? }` of points. */
export function checkBoxSides(value: Any, path: string, label: string): ValidationError[] {
  if (value === undefined) return [];
  if (!isPlainObject(value)) return [err(path, `${label} must be an object of sides in points.`)];
  const errors: ValidationError[] = [];
  for (const side of BOX_EDGES) {
    append(errors, checkNumber(value[side], `${path}/${side}`, `\`${side}\``));
  }
  return errors;
}

export function checkBorders(value: Any, path: string, label: string, edges: readonly string[]): ValidationError[] {
  if (value === undefined) return [];
  if (!isPlainObject(value)) return [err(path, `${label} must be an object keyed by edge.`)];
  const errors: ValidationError[] = [];
  for (const edge of edges) {
    const border = value[edge];
    if (border === undefined) continue;
    const edgePath = `${path}/${edge}`;
    if (!isPlainObject(border)) {
      errors.push(err(edgePath, "A border must be an object (`{ style?, width?, color? }`)."));
      continue;
    }
    append(errors, checkEnum(border.style, `${edgePath}/style`, "Border `style`", BORDER_STYLES));
    append(errors, checkNumber(border.width, `${edgePath}/width`, "Border `width`", true));
    append(errors, checkHex(border.color, `${edgePath}/color`, "Border `color`"));
  }
  return errors;
}

/**
 * Borders a file holds, less what the model does not take: a style, a width or a colour that
 * `checkBorders()` refuses goes, and its edge stays. Also how many values went.
 */
export function cleanBorders(borders: Record<string, unknown>): { borders: Record<string, unknown>; dropped: number } {
  let dropped = 0;
  const out: Record<string, unknown> = {};
  for (const [edge, border] of Object.entries(borders)) {
    const good = Object.entries(border as Any).filter(([key, value]) => checkBorders({ [edge]: { [key]: value } }, "", "", TABLE_EDGES).length === 0);
    dropped += Object.keys(border as Any).length - good.length;
    out[edge] = Object.fromEntries(good);
  }
  return { borders: out, dropped };
}
