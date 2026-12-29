// Pixel edits for images on their way to OneNote (OneNote itself cannot crop or adjust images through any API).
import sharp from "sharp";
import { regionToPixels, type Region } from "./model-image.js";

export interface ImageEdit {
  rotate?: 90 | 180 | 270;
  flip?: "horizontal" | "vertical";
  /** Fractions 0-1 of the image after rotate and flip. */
  crop?: Region;
  grayscale?: boolean;
  /** 1 = unchanged. */
  brightness?: number;
  contrast?: number;
}

/** Applies rotate, flip, crop, then tones. JPEG stays JPEG, everything else becomes PNG. */
export async function editImage(buf: Buffer, e: ImageEdit): Promise<Buffer> {
  const jpeg = (await sharp(buf).metadata()).format === "jpeg";
  // The camera orientation goes into the pixels first, so that rotate and crop work on what the user sees.
  let turned = sharp(await sharp(buf).rotate().png().toBuffer()).rotate(e.rotate ?? 0);
  if (e.flip === "horizontal") turned = turned.flop();
  if (e.flip === "vertical") turned = turned.flip();
  const { data, info } = await turned.png().toBuffer({ resolveWithObject: true });
  let img = sharp(data);
  if (e.crop) img = img.extract(regionToPixels(e.crop, info.width, info.height));
  if (e.grayscale) img = img.grayscale();
  if (e.brightness !== undefined) img = img.modulate({ brightness: e.brightness });
  if (e.contrast !== undefined) img = img.linear(e.contrast, 128 * (1 - e.contrast));
  return (jpeg ? img.jpeg({ quality: 92 }) : img.png()).toBuffer();
}
