/**
 * Runs at most `maxInFlight` tasks at once and queues the rest in arrival
 * order. A finishing task hands its slot straight to the next waiter rather
 * than releasing it, so a task arriving in between cannot claim the same slot
 * and overshoot the cap.
 */
export const createInFlightLimit = (maxInFlight: number) => {
  const waiting: (() => void)[] = []
  let inFlight = 0

  return async <T>(run: () => Promise<T>) => {
    if (inFlight < maxInFlight) {
      inFlight++
    } else {
      await new Promise<void>((resolve) => {
        waiting.push(resolve)
      })
    }
    try {
      return await run()
    } finally {
      const next = waiting.shift()
      if (next) {
        next()
      } else {
        inFlight--
      }
    }
  }
}

/** Waits `ms`, or rejects with the signal's reason as soon as it aborts. */
export const sleep = (ms: number, signal?: AbortSignal) =>
  new Promise<void>((resolve, reject) => {
    if (signal?.aborted) {
      reject(signal.reason)
      return
    }
    const onAbort = () => {
      clearTimeout(timer)
      reject(signal?.reason)
    }
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort)
      resolve()
    }, ms)
    signal?.addEventListener('abort', onAbort, { once: true })
  })
