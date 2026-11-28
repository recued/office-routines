// Export the open document as Office holds it, unsaved changes included: the
// document itself (a .xlsx, .docx, or .pptx package) or a PDF Office renders.
// Office hands the file over in slices, and only one file may be open at a
// time, so the file is always closed, even when sending a slice fails.

export type ExportFormat = 'document' | 'pdf';

export interface ExportResult { bytes: number; slices: number }

function officeCall<T>(start: (callback: (result: Office.AsyncResult<T>) => void) => void, what: string): Promise<T> {
    return new Promise((resolve, reject) => start((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new Error(`${what}: ${result.error?.message || 'Office gave no reason'}.`));
    }));
}

/** A slice's bytes. Office gives a byte array as an array of numbers. */
function sliceBytes(data: unknown): Uint8Array {
    if (data instanceof Uint8Array) return data;
    if (Array.isArray(data)) return Uint8Array.from(data as number[]);
    throw new Error('Office returned a file slice that is not bytes.');
}

/** Base64 for a frame, built in pieces so a large slice never overflows the call stack. */
export function base64(bytes: Uint8Array): string {
    let binary = '';
    for (let start = 0; start < bytes.length; start += 0x8000) {
        binary += String.fromCharCode(...bytes.subarray(start, start + 0x8000));
    }
    return btoa(binary);
}

/** Send the open document, slice by slice, in order. */
export async function exportOfficeDocument(format: ExportFormat, sliceSize: number,
    send: (slice: Uint8Array, index: number, count: number) => Promise<void>): Promise<ExportResult> {
    const type = format === 'pdf' ? Office.FileType.Pdf : Office.FileType.Compressed;
    const file = await officeCall<Office.File>((callback) => Office.context.document.getFileAsync(type, { sliceSize }, callback),
        format === 'pdf' ? 'Office could not make a PDF of the document' : 'Office could not copy the document');
    let bytes = 0;
    try {
        for (let index = 0; index < file.sliceCount; index++) {
            const slice = await officeCall<Office.Slice>((callback) => file.getSliceAsync(index, callback), `Office could not read part ${index + 1} of the file`);
            const data = sliceBytes(slice.data);
            bytes += data.length;
            await send(data, index, file.sliceCount);
        }
    } finally {
        await new Promise<void>((resolve) => file.closeAsync(() => resolve()));
    }
    if (bytes === 0) throw new Error('Office returned an empty file.');
    return { bytes, slices: file.sliceCount };
}
