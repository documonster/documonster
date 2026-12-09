# Image decoder fixtures

Pictures in each raster format the decoders read (`@archive/png-decode`, `@archive/tiff-decode`, `@utils/jpeg`,
`@utils/dib`), and in `decoded.json` the SHA-256 of the RGBA each should decode to — computed by independent decoders,
not by this library:

- `png-*.png` are from Willem van Schaik's PngSuite (2017-07-19, freely redistributable): interlaced and not, every bit
  depth and colour type, `tRNS`. Expected pixels from Pillow 12; 16-bit samples keep their high byte. For
  `png-tbbn0g04.png` Pillow scales the 4-bit samples to 8 bits but compares its `tRNS` value (15) unscaled, so it
  never matches; the expected alpha is the PNG specification's, 0 where the sample is 15.
- `jpeg-*.jpg` were written by Pillow 12 and by libjpeg-turbo's `cjpeg` (`-sample`, `-progressive`, `-restart`,
  `-rgb`, `-arithmetic`): chroma subsampled 2×2, 2×1, 1×2, 3×1 and 4×1, progressive, restart intervals, greyscale, RGB
  and Adobe CMYK. Expected pixels from Pillow 12 (libjpeg-turbo 3, accurate integer DCT, fancy upsampling).
  `jpeg-arithmetic.jpg` is arithmetic-coded, which is not read (`null`).
- `bmp-*.bmp` were written by Pillow (1-, 4- and 8-bit, RLE8, 24-bit) and byte by byte by a script (RLE4, 16-bit
  5-6-5 bitfields, a V5 header with an alpha mask). Expected pixels from Pillow, except `bmp-bf565.bmp`, whose
  channels are widened by repeating their bits as GDI does where Pillow truncates.
- `tiff-*.tif` were written by Pillow (through libtiff) and by `tifffile` 2026.11: palette, bilevel, CMYK, 16-bit
  grey, alpha; LZW, PackBits, DEFLATE, JPEG (YCbCr strips and RGB tiles); big-endian, tiled, planar, predictor 2.
  Expected pixels from Pillow or `tifffile`, whichever wrote the file.
