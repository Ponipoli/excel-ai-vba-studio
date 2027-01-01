import { execFile } from 'child_process';
import { createHash, randomUUID } from 'crypto';
import { promises as fs } from 'fs';
import { tmpdir } from 'os';
import { join, resolve } from 'path';
import * as vscode from 'vscode';

const MAX_PORTABLE_SAVE_BYTES = 128 * 1024 * 1024;
const WINDOWS_SAVE_TIMEOUT_MS = 120_000;

export interface LocalFileIdentitySnapshot {
    sourceSha256: string;
    volumeSerialNumber: string;
    fileId: string;
    linkCount: string;
}

function getExtensionRoot(): string {
    const installed = vscode.extensions.getExtension(
        'steph-tools.excel-ai-vba-studio'
    );
    return installed?.extensionUri.fsPath ?? resolve(__dirname, '..');
}

function getPowerShellPath(): string {
    return process.env.SystemRoot
        ? join(
            process.env.SystemRoot,
            'System32',
            'WindowsPowerShell',
            'v1.0',
            'powershell.exe'
        )
        : 'powershell.exe';
}

function assertExpectedIdentity(
    expected: LocalFileIdentitySnapshot
): void {
    if (
        !/^[0-9a-f]{64}$/.test(expected.sourceSha256) ||
        !/^\d+$/.test(expected.volumeSerialNumber) ||
        !/^\d+$/.test(expected.fileId) ||
        expected.linkCount !== '1'
    ) {
        throw new Error(
            'The loaded workbook does not have a safe Windows file identity.'
        );
    }
}

function assertSaveSize(bytes: Uint8Array): void {
    if (
        bytes.byteLength > MAX_PORTABLE_SAVE_BYTES ||
        !Number.isSafeInteger(bytes.byteLength)
    ) {
        throw new Error(
            `Workbook save exceeds the ${MAX_PORTABLE_SAVE_BYTES}-byte limit.`
        );
    }
}

/** Create a new Save As destination without replacing an existing entry. */
export async function createWindowsWorkbookExclusive(
    filePath: string,
    bytes: Uint8Array
): Promise<void> {
    if (process.platform !== 'win32') {
        throw new Error('Exclusive workbook creation requires Windows.');
    }
    assertSaveSize(bytes);
    const expectedSha256 = createHash('sha256').update(bytes).digest('hex');
    const handle = await fs.open(filePath, 'wx+');
    try {
        let offset = 0;
        while (offset < bytes.byteLength) {
            const { bytesWritten } = await handle.write(
                bytes,
                offset,
                bytes.byteLength - offset,
                offset
            );
            if (bytesWritten === 0) {
                throw new Error('The new workbook stopped accepting save data.');
            }
            offset += bytesWritten;
        }
        await handle.truncate(bytes.byteLength);
        await handle.sync();
        const stats = await handle.stat({ bigint: true });
        if (
            !stats.isFile() ||
            stats.size !== BigInt(bytes.byteLength) ||
            stats.nlink !== 1n
        ) {
            throw new Error('The new workbook does not have a safe file identity.');
        }
        const saved = Buffer.allocUnsafe(bytes.byteLength);
        offset = 0;
        while (offset < saved.byteLength) {
            const { bytesRead } = await handle.read(
                saved,
                offset,
                saved.byteLength - offset,
                offset
            );
            if (bytesRead === 0) {
                throw new Error('The new workbook ended during save verification.');
            }
            offset += bytesRead;
        }
        if (createHash('sha256').update(saved).digest('hex') !== expectedSha256) {
            throw new Error('The new workbook does not match the save payload.');
        }
    } finally {
        await handle.close();
    }
}

/**
 * Replace the default stream through the same locked Windows handle that was
 * identity- and hash-checked. This deliberately avoids resolving the pathname
 * again at the write sink, while retaining the file's ACL and named streams.
 */
export async function saveWindowsWorkbookInPlace(
    filePath: string,
    bytes: Uint8Array,
    expected: LocalFileIdentitySnapshot
): Promise<LocalFileIdentitySnapshot> {
    if (process.platform !== 'win32') {
        throw new Error('The identity-bound workbook writer requires Windows.');
    }
    assertSaveSize(bytes);
    assertExpectedIdentity(expected);

    const savedSha256 = createHash('sha256').update(bytes).digest('hex');
    const temporaryDirectory = await fs.mkdtemp(
        join(tmpdir(), 'excel-ai-workbook-save-')
    );
    const payloadPath = join(
        temporaryDirectory,
        `payload-${randomUUID().toLowerCase()}.bin`
    );
    await fs.writeFile(
        payloadPath,
        Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength),
        { flag: 'wx', mode: 0o600 }
    );

    try {
        const scriptPath = join(
            getExtensionRoot(),
            'scripts',
            'save-workbook-in-place.ps1'
        );
        const stdout = await new Promise<string>((resolvePromise, reject) => {
            execFile(
                getPowerShellPath(),
                [
                    '-NoLogo',
                    '-NoProfile',
                    '-NonInteractive',
                    '-ExecutionPolicy',
                    'Bypass',
                    '-File',
                    scriptPath,
                    '-WorkbookPath',
                    filePath,
                    '-PayloadPath',
                    payloadPath,
                    '-ExpectedSourceSha256',
                    expected.sourceSha256,
                    '-ExpectedPayloadSha256',
                    savedSha256,
                    '-ExpectedVolumeSerialNumber',
                    expected.volumeSerialNumber,
                    '-ExpectedFileId',
                    expected.fileId,
                ],
                {
                    windowsHide: true,
                    timeout: WINDOWS_SAVE_TIMEOUT_MS,
                    maxBuffer: 128 * 1024,
                },
                (error, output, stderr) => {
                    if (error) {
                        reject(
                            new Error(
                                String(stderr || output || error.message).trim()
                            )
                        );
                        return;
                    }
                    resolvePromise(String(output));
                }
            );
        });
        let result: {
            sourceSha256?: unknown;
            volumeSerialNumber?: unknown;
            fileId?: unknown;
            linkCount?: unknown;
        };
        try {
            result = JSON.parse(stdout.trim()) as typeof result;
        } catch (error) {
            throw new Error('The Windows workbook writer returned invalid output.', {
                cause: error,
            });
        }
        if (
            result.sourceSha256 !== savedSha256 ||
            result.volumeSerialNumber !== expected.volumeSerialNumber ||
            result.fileId !== expected.fileId ||
            result.linkCount !== '1'
        ) {
            throw new Error(
                'The Windows workbook writer did not preserve the checked file identity.'
            );
        }
        return result as LocalFileIdentitySnapshot;
    } finally {
        await fs.rm(temporaryDirectory, { recursive: true, force: true });
    }
}
