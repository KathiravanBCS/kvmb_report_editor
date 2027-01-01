/**
 * Runs `task` and resolves no sooner than `minMs` after it started. A loading
 * spinner tied directly to an instant, local operation (applying a watermark
 * to the in-memory page design, say) would otherwise flash on and off faster
 * than it can be read — this keeps it visible long enough to register.
 */
export const withMinDuration = async <T>(task: () => T | Promise<T>, minMs = 300): Promise<T> => {
    const started = Date.now();
    const result = await task();
    const remaining = minMs - (Date.now() - started);

    if (remaining > 0) await new Promise((resolve) => setTimeout(resolve, remaining));

    return result;
};
