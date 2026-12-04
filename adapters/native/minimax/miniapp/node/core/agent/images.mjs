import { SuiteError } from '../errors.mjs';

export const IMAGE_LIMITS = Object.freeze({ maxImageBytes: 10 * 1024 * 1024, maxBatchImageBytes: 20 * 1024 * 1024 });
const IMAGE_TYPES = ['image/png', 'image/jpeg'];
const BASE64 = /^[A-Za-z0-9+/]*={0,2}$/;
const invalid = (index, message) => { throw new SuiteError('invalid-edit', `Operation ${index + 1}: ${message}`, { index }); };
const base64Bytes = value => Math.floor(value.length * 3 / 4) - (value.endsWith('==') ? 2 : value.endsWith('=') ? 1 : 0);

export function validatedImageBytes(op, index, total) {
  if (!IMAGE_TYPES.includes(op.imageType) || typeof op.imageBase64 !== 'string' || !op.imageBase64 || !BASE64.test(op.imageBase64)) invalid(index, 'the image was not loaded; give the path of a PNG or JPEG file.');
  const bytes = base64Bytes(op.imageBase64);
  if (bytes > IMAGE_LIMITS.maxImageBytes) invalid(index, `the image is larger than ${IMAGE_LIMITS.maxImageBytes / 1024 / 1024} MB.`);
  const imageBytes = total + bytes;
  if (imageBytes > IMAGE_LIMITS.maxBatchImageBytes) invalid(index, `images in one edit add up to more than ${IMAGE_LIMITS.maxBatchImageBytes / 1024 / 1024} MB; split the edit.`);
  return imageBytes;
}
