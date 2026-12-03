interface EmfConvertOptions {

    maxWidth?: number;

    maxHeight?: number;

    dpiScale?: number;

    maxCanvasDimension?: number;

    maxRecords?: number;

    fontFamilyMap?: Record<string, string>;

    symbolTextMap?: (family: string, text: string) => string | null;
}
/**
 * Converts an EMF (Enhanced Metafile) binary buffer to a PNG data-URL string
 * by parsing the EMF header, iterating over all EMR records, and replaying
 * them onto an in-memory canvas. Embedded EMF+ (GDI+) records found inside
 * EMR_COMMENT payloads are handled transparently.
 *
 * The canvas is rendered at a configurable DPI scale (default 2x) to produce
 * sharper output when displayed at CSS logical-pixel sizes. This is important
 * for presentations viewed on HiDPI/Retina displays.
 *
 * Returns `null` when:
 * - The buffer does not begin with a valid EMR_HEADER record.
 * - The logical bounds are zero-sized or negative.
 * - No canvas API is available (e.g. headless test environment).
 *
 * @param buffer  - The raw EMF file bytes.
 * @param options - Optional {@link EmfConvertOptions} controlling output size,
 *   DPI scale, record limits, and font mapping.
 * @returns A `data:image/png;base64,…` string, or `null` on failure.
 */
declare function convertEmfToDataUrl(buffer: ArrayBuffer, options?: EmfConvertOptions, recursionDepth?: number): Promise<string | null>;
/**
 * Converts a WMF (Windows Metafile) binary buffer to a PNG data-URL string.
 *
 * WMF is the older 16-bit metafile format with simpler record types than EMF.
 * This function parses the optional Aldus placeable header, the WMF header,
 * and then replays all META_* records onto a canvas.
 *
 * The canvas is rendered at a configurable DPI scale (default 2x) for
 * sharper output on HiDPI displays.
 *
 * Returns `null` when:
 * - The header cannot be parsed or reports invalid dimensions.
 * - No canvas API is available.
 *
 * @param buffer  - The raw WMF file bytes.
 * @param options - Optional {@link EmfConvertOptions} controlling output size,
 *   DPI scale, record limits, and font mapping.
 * @returns A `data:image/png;base64,…` string, or `null` on failure.
 */
declare function convertWmfToDataUrl(buffer: ArrayBuffer, options?: EmfConvertOptions, recursionDepth?: number): Promise<string | null>;

declare const DEFAULT_DPI_SCALE = 1;

export { DEFAULT_DPI_SCALE, type EmfConvertOptions, convertEmfToDataUrl, convertWmfToDataUrl };
