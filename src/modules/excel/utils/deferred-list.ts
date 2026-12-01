/**
 * A list whose items are produced each time it is iterated rather than held — so that something walking a model can
 * visit a sheet's rows one at a time instead of after all of them have been built.
 *
 * `modelHash` hashes one exactly as it hashes an array with the same items, which is what lets the XLSB reader hash a
 * workbook as read without building its whole model: see `getWorkbookModelForHash`.
 */
export class DeferredList<T> implements Iterable<T> {
  constructor(private readonly produce: () => Iterable<T>) {}

  [Symbol.iterator](): Iterator<T> {
    return this.produce()[Symbol.iterator]();
  }

  /** A list of `fn` applied to each item, deferred in turn. */
  map<U>(fn: (item: T) => U): DeferredList<U> {
    const source = this.produce;
    return new DeferredList(function* () {
      for (const item of source()) {
        yield fn(item);
      }
    });
  }
}
