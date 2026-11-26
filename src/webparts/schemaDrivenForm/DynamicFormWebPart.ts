
import * as React from 'react';
import * as ReactDom from 'react-dom';

import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';

import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';


import { SPHttpClient } from '@microsoft/sp-http';

import SchemaDrivenFormShell from './components/SchemaDrivenFormShell';
import {
  ISchemaDrivenFormProps,
  IFieldOverride
} from './models/ISchemaDrivenFormProps';

export interface ISchemaDrivenFormWebPartProps {
  libraryTitle: string;
  schemaFileServerRelativeUrl: string;
  submissionLibraryId: string;
  fieldOverrides: IFieldOverride[];
}

interface IListItem {
  Id: string;
  Title: string;
  BaseTemplate: number;
  Hidden: boolean;
}

interface IFileItem {
  File?: {
    Name: string;
    ServerRelativeUrl: string;
  };
  FSObjType?: number;
}

interface IResult<T> {
  value: T[];
  '@odata.nextLink'?: string;
}

interface IOption {
  key: string;
  text: string;
}

const NO_OVERRIDES: IFieldOverride[] = [];

export default class DynamicFormWebPart extends BaseClientSideWebPart<ISchemaDrivenFormWebPartProps> {

  private schemaLibraries: IOption[] = [];
  private submissionLists: IOption[] = [];
  private schemaFiles: IOption[] = [];

  private loadingLibraries: boolean = false;
  private loadingFiles: boolean = false;

  private disposed: boolean = false;

  private libraryRequestId: number = 0;
  private fileRequestId: number = 0;

  public async onInit(): Promise<void> {
    await super.onInit();

    await this.loadLibraries();

    if (this.disposed) {
      return;
    }

    if (this.properties.libraryTitle) {
      await this.loadSchemaFiles(this.properties.libraryTitle);
    }
  }

  protected get disableReactivePropertyChanges(): boolean {
    return false;
  }

  private refreshPropertyPane(): void {
    if (this.disposed) {
      return;
    }

    if (this.context.propertyPane.isPropertyPaneOpen()) {
      this.context.propertyPane.refresh();
    }
  }

  private getQueryValue(name: string): string {
    try {
      const params = new URLSearchParams(window.location.search);
      const wanted = name.toLowerCase();

      let found = '';

      params.forEach((value, key) => {
        if (!found && key.toLowerCase() === wanted) {
          found = value;
        }
      });

      return found.trim();
    } catch (error) {
      console.error('Unable to read URL parameter:', error);
      return '';
    }
  }

  private getSchemaFromUrl(): string {
    const value = this.getQueryValue('schema');

    if (!value) {
      return '';
    }

    try {
      const schemaUrl = new URL(value, window.location.origin);

      if (schemaUrl.origin !== window.location.origin) {
        console.error('External schema URLs are not allowed.');
        return '';
      }

      if (!schemaUrl.pathname.toLowerCase().endsWith('.json')) {
        console.error('Schema URL must point to a JSON file.');
        return '';
      }

      return decodeURIComponent(schemaUrl.pathname);
    } catch (error) {
      console.error('Invalid schema URL:', error);
      return '';
    }
  }

  private getSubmissionListFromUrl(): string {
    const value =
      this.getQueryValue('submissionListId') ||
      this.getQueryValue('submissionLibraryId');

    return /^[0-9a-fA-F-]{36}$/.test(value) ? value : '';
  }

  private async getAll<T>(url: string): Promise<T[]> {
    const all: T[] = [];
    let next: string | undefined = url;

    while (next) {
      if (this.disposed) {
        return all;
      }

      const response = await this.context.spHttpClient.get(
        next,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(
          `SharePoint request failed: ${response.status} ${await response.text()}`
        );
      }

      const page = await response.json() as IResult<T>;

      all.push(...(page.value || []));

      next = page['@odata.nextLink'];
    }

    return all;
  }

  private async loadLibraries(): Promise<void> {
    const requestId = ++this.libraryRequestId;

    this.loadingLibraries = true;

    try {
      const webUrl = this.context.pageContext.web.absoluteUrl;

      const libraryUrl =
        `${webUrl}/_api/web/lists` +
        `?$select=Id,Title,BaseTemplate,Hidden` +
        `&$filter=BaseTemplate eq 101 and Hidden eq false` +
        `&$orderby=Title`;

      const listUrl =
        `${webUrl}/_api/web/lists` +
        `?$select=Id,Title,BaseTemplate,Hidden` +
        `&$filter=BaseTemplate eq 100 and Hidden eq false` +
        `&$orderby=Title`;

      const [libraries, lists] = await Promise.all([
        this.getAll<IListItem>(libraryUrl),
        this.getAll<IListItem>(listUrl)
      ]);

      if (
        this.disposed ||
        requestId !== this.libraryRequestId
      ) {
        return;
      }

      this.schemaLibraries = libraries.map((item) => ({
        key: item.Title,
        text: item.Title
      }));

      this.submissionLists = lists.map((item) => ({
        key: item.Id.replace(/[{}]/g, ''),
        text: item.Title
      }));

    } catch (error) {
      console.error(
        'Could not load SharePoint libraries and lists:',
        error
      );
    } finally {
      if (
        !this.disposed &&
        requestId === this.libraryRequestId
      ) {
        this.loadingLibraries = false;
        this.refreshPropertyPane();
      }
    }
  }

  private async loadSchemaFiles(libraryTitle: string): Promise<void> {
    const requestId = ++this.fileRequestId;

    this.loadingFiles = true;
    this.schemaFiles = [];

    this.refreshPropertyPane();

    try {
      const title = libraryTitle.replace(/'/g, "''");

      const url =
        `${this.context.pageContext.web.absoluteUrl}` +
        `/_api/web/lists/getbytitle('${title}')/items` +
        `?$select=File/Name,File/ServerRelativeUrl,FSObjType` +
        `&$expand=File` +
        `&$filter=FSObjType eq 0` +
        `&$top=5000`;

      const items = await this.getAll<IFileItem>(url);

      if (
        this.disposed ||
        requestId !== this.fileRequestId
      ) {
        return;
      }

      const files: IOption[] = [];

      items.forEach((item) => {
        if (
          item.File &&
          item.File.Name.toLowerCase().endsWith('.json')
        ) {
          files.push({
            key: item.File.ServerRelativeUrl,
            text: item.File.Name
          });
        }
      });

      this.schemaFiles = files.sort(
        (a, b) => a.text.localeCompare(b.text)
      );

    } catch (error) {
      console.error(
        'Could not load JSON schema files:',
        error
      );
    } finally {
      if (
        !this.disposed &&
        requestId === this.fileRequestId
      ) {
        this.loadingFiles = false;
        this.refreshPropertyPane();
      }
    }
  }

  protected onPropertyPaneFieldChanged(
    path: string,
    oldValue: unknown,
    newValue: unknown
  ): void {
    super.onPropertyPaneFieldChanged(
      path,
      oldValue,
      newValue
    );

    if (
      path === 'libraryTitle' &&
      newValue !== oldValue
    ) {
      // Cancel any previous file request.
      this.fileRequestId++;

      this.schemaFiles = [];
      this.loadingFiles = false;

      // Do not call this.render() here.
      this.properties.schemaFileServerRelativeUrl = '';

      if (
        typeof newValue === 'string' &&
        newValue.trim()
      ) {
        this.loadSchemaFiles(newValue).catch((error: unknown) => {
          console.error('Error loading schema files:', error);
        });
      } else {
        this.refreshPropertyPane();
      }
    }
  }

  public render(): void {
    if (this.disposed) {
      return;
    }

    const urlSchema = this.getSchemaFromUrl();

    const schemaUrl =
      urlSchema ||
      this.properties.schemaFileServerRelativeUrl ||
      '';

    const urlSubmissionId =
      this.getSubmissionListFromUrl();

    const submissionId =
      urlSubmissionId ||
      this.properties.submissionLibraryId ||
      '';

    const element: React.ReactElement<ISchemaDrivenFormProps> =
      React.createElement(SchemaDrivenFormShell, {
        context: this.context,
        libraryTitle: this.properties.libraryTitle || '',
        schemaFileServerRelativeUrl: schemaUrl,
        submissionLibraryId: submissionId,
        fieldOverrides:
          this.properties.fieldOverrides || NO_OVERRIDES
      });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    this.disposed = true;

    this.libraryRequestId++;
    this.fileRequestId++;

    ReactDom.unmountComponentAtNode(this.domElement);

    super.onDispose();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description:
              'Configure the JSON schema source and SharePoint submission list.'
          },

          groups: [
            {
              groupName: 'Schema source',

              groupFields: [
                PropertyPaneDropdown('libraryTitle', {
                  label: 'Schema Document Library',
                  options: this.schemaLibraries,
                  disabled: this.loadingLibraries
                }),

                PropertyPaneDropdown('schemaFileServerRelativeUrl', {
                  label: 'JSON Schema File',
                  options: this.schemaFiles,

                  disabled:
                    !this.properties.libraryTitle ||
                    this.loadingFiles ||
                    this.schemaFiles.length === 0
                })
              ]
            },

            {
              groupName: 'Submission destination',

              groupFields: [
                PropertyPaneDropdown('submissionLibraryId', {
                  label: 'SharePoint Submission List',
                  options: this.submissionLists,

                  disabled:
                    this.loadingLibraries ||
                    this.submissionLists.length === 0
                })
              ]
            },

            {
              groupName: 'Field customization',

              groupFields: [
                PropertyFieldCollectionData('fieldOverrides', {
                  key: 'fieldOverrides',
                  label: 'Add / change / hide fields',
                  panelHeader: 'Field customization',
                  manageBtnLabel: 'Manage fields',

                  value:
                    this.properties.fieldOverrides || [],

                  fields: [
                    {
                      id: 'name',
                      title: 'Field name (key)',
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: 'label',
                      title: 'Label',
                      type: CustomCollectionFieldType.string
                    },
                    {
                      id: 'type',
                      title: 'Type (new fields only)',
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        { key: 'text', text: 'Text' },
                        { key: 'textarea', text: 'Multi-line text' },
                        { key: 'number', text: 'Number' },
                        { key: 'date', text: 'Date' },
                        { key: 'choice', text: 'Choice' },
                        { key: 'boolean', text: 'Yes/No' }
                      ]
                    },
                    {
                      id: 'choices',
                      title: 'Choices (comma separated)',
                      type: CustomCollectionFieldType.string
                    },
                    {
                      id: 'requirement',
                      title: 'Mandatory',
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        { key: 'default', text: 'Schema default' },
                        { key: 'required', text: 'Mandatory' },
                        { key: 'optional', text: 'Optional' }
                      ]
                    },
                    {
                      id: 'hidden',
                      title: 'Hide field',
                      type: CustomCollectionFieldType.boolean
                    }
                  ],

                  disabled:
                    !this.properties.schemaFileServerRelativeUrl
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
