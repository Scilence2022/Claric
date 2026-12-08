async function loadEngine() {
    return import(/* webpackChunkName: "word-revision-diff" */ './revision-diff.js');
}

/** Load native edit verification before any host reads or writes. Keeping
 * the locator off the startup path leaves room for equation-aware readers.
 * @param {Word.RequestContext} context @param {Word.Range} range
 * @param {string} before @param {string} after @param {function} [log] @param {object} [options]
 */
export async function tryRevisionDiff(context, range, before, after, log = () => {}, options = {}) {
    const engine = await loadEngine();
    return engine.tryRevisionDiff(context, range, before, after, log, options);
}

/**
 * Batched chunk preflight loader. Falls back to sequential `tryRevisionDiff`
 * calls when `revision-diff.js` is replaced with a minimal test mock.
 * @param {Word.RequestContext} context
 * @param {Array<object>} items
 * @param {function} [log]
 */
export async function preflightRevisionDiffBatch(context, items, log = () => {}) {
    const engine = await loadEngine();
    if (typeof engine.preflightRevisionDiffBatch === 'function') {
        return engine.preflightRevisionDiffBatch(context, items, log);
    }
    for (const item of items) {
        await engine.tryRevisionDiff(context, item.range, item.before, item.after, log, item.options);
    }
}

export async function getRevisionDiffBatchTools() {
    const engine = await loadEngine();
    if (typeof engine.applyRevisionDiffBatch !== 'function'
        || typeof engine.peekCachedPreflightPlan !== 'function'
        || typeof engine.confirmPreflightBaselines !== 'function') {
        return null;
    }
    return {
        peekCachedPreflightPlan: engine.peekCachedPreflightPlan,
        confirmPreflightBaselines: engine.confirmPreflightBaselines,
        applyRevisionDiffBatch: engine.applyRevisionDiffBatch,
    };
}
