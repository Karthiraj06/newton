
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { IJsonSchema } from '../models/ISchemaDrivenFormProps';

export class SharePointSchemaReader {
  public constructor(
    private readonly context: WebPartContext
  ) {}

  public async read(
    serverRelativeUrl: string
  ): Promise<IJsonSchema> {

    if (!serverRelativeUrl || !serverRelativeUrl.trim()) {
      throw new Error('Schema file URL is empty.');
    }

    if (!serverRelativeUrl.startsWith('/')) {
      throw new Error('Schema URL must be server-relative.');
    }

    const webUrl = this.context.pageContext.web.absoluteUrl;

    // Escape apostrophes for the SharePoint OData string literal.
    const escapedPath = serverRelativeUrl.replace(/'/g, "''");

    // Encode URL characters while preserving the OData path structure.
    const encodedPath = encodeURI(escapedPath)
      .replace(/#/g, '%23')
      .replace(/\?/g, '%3F');

    const requestUrl =
      `${webUrl}/_api/web/GetFileByServerRelativePath` +
      `(decodedurl='${encodedPath}')/$value`;

    const response = await this.context.spHttpClient.get(
      requestUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json'
        }
      }
    );

    if (!response.ok) {
      throw new Error(
        `Schema request failed (${response.status}): ${await response.text()}`
      );
    }

    const text = (await response.text()).replace(/^\uFEFF/, '');

    try {
      return JSON.parse(text) as IJsonSchema;
    } catch (error) {
      throw new Error(
        `Invalid JSON schema: ${
          error instanceof Error ? error.message : String(error)
        }`
      );
    }
  }
}
