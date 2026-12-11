import { SPHttpClient } from '@microsoft/sp-http';
import { SpApiClient, folderApi, odata } from './spCore';

// Uploads a file into a folder, overwriting a file of the same name. Used by
// "Save to SharePoint" so a report outlives one browser's local history.
//
// A plain POST (not getJson/postJson): the body is binary and the response is
// not consumed. jsonRequest/jsonResponse are off for the same reason as the
// $batch call in spCore.ts. This is a single user-initiated request, so it does
// not go through the scan throttling gate.
export async function uploadFile(
  client: SpApiClient,
  siteUrl: string,
  folderServerRelativeUrl: string,
  fileName: string,
  blob: Blob,
): Promise<void> {
  const url = `${folderApi(siteUrl, folderServerRelativeUrl)}/Files/AddUsingPath(decodedurl='${encodeURIComponent(odata(fileName))}',overwrite=true)`;
  const config = SPHttpClient.configurations.v1.overrideWith({ jsonRequest: false, jsonResponse: false });
  const resp = await client.context.spHttpClient.post(url, config, {
    headers: { 'Content-Type': 'application/octet-stream', Accept: 'application/json;odata=nometadata' },
    body: blob,
  });
  if (!resp.ok) {
    const text = await resp.text();
    throw new Error(`HTTP ${resp.status} — ${text.substring(0, 300)}`);
  }
}
