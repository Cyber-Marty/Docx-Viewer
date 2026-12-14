import * as vscode from 'vscode';
import * as fs from 'fs/promises';
import { convertOdtBufferToHtml, convertOdtFileToHtml } from './math_converter';

export class OdtHandler {
    public static async renderOdt(uri: vscode.Uri): Promise<string> {
        try {
            if (uri.scheme !== 'file') {
                const fileData = await vscode.workspace.fs.readFile(uri);
                if (fileData.byteLength === 0) {
                    return '';
                }
                return await convertOdtBufferToHtml(Buffer.from(fileData));
            }

            const stat = await fs.stat(uri.fsPath);
            if (stat.size === 0) {
                return '';
            }
            return await convertOdtFileToHtml(uri.fsPath);
        } catch (error) {
            console.error('Error converting ODT:', error);
            throw new Error(`Failed to convert ODT file: ${error}`);
        }
    }
}
