/**
 * The most pixels an image decoder decodes. Its buffers are allocated from the size a header declares, and a crafted
 * header can declare any size at all, so every decoder refuses more than this — 400 MB of RGBA.
 */
export const MAX_IMAGE_PIXELS = 100_000_000;
