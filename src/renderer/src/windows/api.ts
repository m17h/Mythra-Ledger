/** The bridge to main about windows (preload/views.ts); absent in a browser. */
export const viewsApi = () => (typeof window === 'undefined' ? undefined : window.api?.views)
