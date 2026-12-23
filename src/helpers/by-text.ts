/** Texts at least this long are told apart below: V8 hashes one by its length alone, and a shorter one by all of it. */
const LONG = 16384;

/** One text, or where the texts below differ: the unit at `at` leads on to each. */
type Node<T> = { text: string; value: T } | { at: number; next: Map<number, Node<T>> };

/**
 * A map by text for keys that are long and much alike, such as pictures as data URLs or long link targets. A `Map`
 * may compare such a key with every other of its length, in full, at each lookup. Here a
 * lookup reads one unit for each place where the keys are known to differ, then compares with
 * the one key left, in full, so two texts are never taken for each other. That comparison is
 * immediate for a string that is the key itself, so using one string in many places costs
 * what the string does once.
 */
export class ByText<T> {
  private readonly short = new Map<string, T>();
  private readonly long = new Map<number, Node<T>>();

  /** How many texts it holds. */
  size = 0;

  get(text: string): T | undefined {
    if (text.length < LONG) return this.short.get(text);
    let node = this.long.get(text.length);
    while (node !== undefined && "next" in node) node = node.next.get(text.charCodeAt(node.at));
    return node !== undefined && node.text === text ? node.value : undefined;
  }

  /** Add a text that is not here yet. */
  add(text: string, value: T): void {
    this.size++;
    if (text.length < LONG) {
      this.short.set(text, value);
      return;
    }
    const leaf = { text, value };
    let into: Map<number, Node<T>> = this.long;
    let key = text.length;
    let node = into.get(key);
    while (node !== undefined && "next" in node) {
      into = node.next;
      key = text.charCodeAt(node.at);
      node = into.get(key);
    }
    if (node === undefined) {
      into.set(key, leaf);
      return;
    }
    let at = 0;
    while (text.charCodeAt(at) === node.text.charCodeAt(at)) at++;
    into.set(key, { at, next: new Map<number, Node<T>>([[node.text.charCodeAt(at), node], [text.charCodeAt(at), leaf]]) });
  }
}
