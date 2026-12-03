/**
 * A paged listing. Await it for the first page; iterate it with `for await`
 * for every item across every page, fetched as you go. Breaking out of the
 * loop stops the fetching. Nothing is requested until you do one or the other,
 * and awaiting then iterating reuses the first page.
 */
export class Paginated<T, Page extends { nextPageToken: string | null }>
  implements PromiseLike<Page>, AsyncIterable<T>
{
  private readonly fetchPage: (pageToken: string | undefined) => Promise<Page>
  private readonly itemsOf: (page: Page) => readonly T[]
  private readonly startToken: string | undefined
  private firstPage: Promise<Page> | null = null

  public constructor({
    fetchPage,
    itemsOf,
    pageToken
  }: {
    fetchPage: (pageToken: string | undefined) => Promise<Page>
    itemsOf: (page: Page) => readonly T[]
    pageToken?: string
  }) {
    this.fetchPage = fetchPage
    this.itemsOf = itemsOf
    this.startToken = pageToken
  }

  // Awaiting a listing gives its first page, by design.
  // oxlint-disable-next-line unicorn/no-thenable
  public then<Fulfilled = Page, Rejected = never>(
    onFulfilled?: ((page: Page) => Fulfilled | PromiseLike<Fulfilled>) | null,
    onRejected?: ((reason: unknown) => Rejected | PromiseLike<Rejected>) | null
  ) {
    return this.first().then(onFulfilled, onRejected)
  }

  public catch<Rejected = never>(onRejected?: ((reason: unknown) => Rejected | PromiseLike<Rejected>) | null) {
    return this.first().catch(onRejected)
  }

  public finally(onFinally?: (() => void) | null) {
    return this.first().finally(onFinally)
  }

  public async *[Symbol.asyncIterator]() {
    let page = await this.first()
    for (;;) {
      yield* this.itemsOf(page)
      if (!page.nextPageToken) {
        return
      }
      page = await this.fetchPage(page.nextPageToken)
    }
  }

  private first() {
    this.firstPage ??= this.fetchPage(this.startToken)
    return this.firstPage
  }
}
