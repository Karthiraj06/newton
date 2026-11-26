import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';

export class SharePointSchemaWriter {
  public constructor(private readonly context: WebPartContext) {}

  /** Overwrites an existing JSON schema file in SharePoint. */
  public async write(serverRelativeUrl: string, json: string): Promise<void> {
    if (!serverRelativeUrl || !serverRelativeUrl.trim()) {
      throw new Error('Schema file URL is empty.');
    }

    if (!serverRelativeUrl.startsWith('/')) {
      throw new Error('Schema file URL must be server-relative.');
    }

    // Validate before sending anything to SharePoint.
    try {
      JSON.parse(json);
    } catch (error) {
      throw new Error(
        `Cannot save invalid JSON: ${error instanceof Error ? error.message : String(error)}`
      );
    }

    const cleanUrl = serverRelativeUrl.split('?')[0].split('#')[0];
    const slashIndex = cleanUrl.lastIndexOf('/');

    if (slashIndex <= 0 || slashIndex === cleanUrl.length - 1) {
      throw new Error('Invalid schema file path.');
    }

    const folderPath = cleanUrl.substring(0, slashIndex);
    const fileName = cleanUrl.substring(slashIndex + 1);

    // SharePoint decodedurl parameters are OData string literals.
    // Double apostrophes and preserve path separators.
    const odataPath = (value: string): string =>
      encodeURI(value.replace(/'/g, "''"));

    const requestUrl =
      `${this.context.pageContext.web.absoluteUrl}` +
      `/_api/web/GetFolderByServerRelativePath(decodedurl='${odataPath(folderPath)}')` +
      `/Files/AddUsingPath(decodedurl='${odataPath(fileName)}',overwrite=true)`;

    const response = await this.context.spHttpClient.post(
      requestUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/octet-stream'
        },
        body: json
      }
    );

    if (!response.ok) {
      const details = await response.text();
      throw new Error(
        `Could not save schema (${response.status} ${response.statusText}): ${details}`
      );
    }
  }
}
