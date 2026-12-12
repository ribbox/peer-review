'use strict';

const zlib = require('zlib');

const SIG_EOCD = 0x06054b50;
const SIG_CEN = 0x02014b50;
const SIG_LOC = 0x04034b50;

/**
 * Walk a ZIP (xlsx) and inflate every member with a hard output cap.
 * Never trusts declared uncompressed sizes — only actual inflate output.
 */
function assertSafeZipBuffer(buffer, maxUncompressedBytes) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 22) {
    const err = new Error('Invalid or corrupted .xlsx file');
    err.status = 400;
    throw err;
  }

  const eocd = findEocd(buffer);
  if (eocd < 0) {
    const err = new Error('Invalid or corrupted .xlsx file');
    err.status = 400;
    throw err;
  }

  const entryCount = buffer.readUInt16LE(eocd + 10);
  const cenSize = buffer.readUInt32LE(eocd + 12);
  const cenOffset = buffer.readUInt32LE(eocd + 16);
  if (cenOffset + cenSize > buffer.length) {
    const err = new Error('Invalid or corrupted .xlsx file');
    err.status = 400;
    throw err;
  }

  let total = 0;
  let pos = cenOffset;
  for (let i = 0; i < entryCount; i++) {
    if (pos + 46 > buffer.length || buffer.readUInt32LE(pos) !== SIG_CEN) {
      const err = new Error('Invalid or corrupted .xlsx file');
      err.status = 400;
      throw err;
    }
    const method = buffer.readUInt16LE(pos + 10);
    const compSize = buffer.readUInt32LE(pos + 20);
    const nameLen = buffer.readUInt16LE(pos + 28);
    const extraLen = buffer.readUInt16LE(pos + 30);
    const commentLen = buffer.readUInt16LE(pos + 32);
    const localOffset = buffer.readUInt32LE(pos + 42);
    pos += 46 + nameLen + extraLen + commentLen;

    if (localOffset + 30 > buffer.length || buffer.readUInt32LE(localOffset) !== SIG_LOC) {
      const err = new Error('Invalid or corrupted .xlsx file');
      err.status = 400;
      throw err;
    }
    const locNameLen = buffer.readUInt16LE(localOffset + 26);
    const locExtraLen = buffer.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + locNameLen + locExtraLen;
    if (dataStart + compSize > buffer.length) {
      const err = new Error('Invalid or corrupted .xlsx file');
      err.status = 400;
      throw err;
    }

    const compressed = buffer.subarray(dataStart, dataStart + compSize);
    const remaining = maxUncompressedBytes - total;
    if (remaining <= 0) {
      const err = new Error('Workbook is too large to process');
      err.status = 413;
      throw err;
    }

    let produced;
    if (method === 0) {
      // Stored — payload is already uncompressed.
      if (compSize > remaining) {
        const err = new Error('Workbook is too large to process');
        err.status = 413;
        throw err;
      }
      produced = compSize;
    } else if (method === 8) {
      try {
        const out = zlib.inflateRawSync(compressed, {
          maxOutputLength: remaining,
        });
        produced = out.length;
      } catch (e) {
        if (
          e &&
          (e.code === 'ERR_BUFFER_TOO_LARGE' ||
            /exceed|too large|memory/i.test(String(e.message || e)))
        ) {
          const err = new Error('Workbook is too large to process');
          err.status = 413;
          throw err;
        }
        const err = new Error('Invalid or corrupted .xlsx file');
        err.status = 400;
        throw err;
      }
    } else {
      const err = new Error('Unsupported compression in .xlsx');
      err.status = 400;
      throw err;
    }

    total += produced;
    if (total > maxUncompressedBytes) {
      const err = new Error('Workbook is too large to process');
      err.status = 413;
      throw err;
    }
  }

  return total;
}

function findEocd(buffer) {
  const start = Math.max(0, buffer.length - (65_535 + 22));
  for (let i = buffer.length - 22; i >= start; i--) {
    if (buffer.readUInt32LE(i) === SIG_EOCD) return i;
  }
  return -1;
}

module.exports = {
  assertSafeZipBuffer,
};
