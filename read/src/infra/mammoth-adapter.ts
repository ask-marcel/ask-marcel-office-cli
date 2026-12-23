import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from './graph-client.ts';
import { officeReadError } from './office-password.ts';

const mammothToHtml = async (bytes: Uint8Array): Promise<Result<string, GraphError>> => {
  try {
    // Lazy-load mammoth (~158 ms init) so non-docx commands don't pay for it at
    // startup — it loads only on the first .docx conversion.
    const { default: mammoth } = await import('mammoth');
    const result = await mammoth.convertToHtml({ buffer: Buffer.from(bytes) });
    return ok(result.value);
  } catch (e) {
    return officeReadError(bytes, 'docx', 'docx conversion failed', e);
  }
};

export { mammothToHtml };
