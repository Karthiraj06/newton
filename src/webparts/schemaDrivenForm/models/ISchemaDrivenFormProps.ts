import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IPeoplePickerConfig {
  principalTypes?: number[];
  allowMultiple?: boolean;
  personSelectionLimit?: number;
  showTooltip?: boolean;
  resolveDelay?: number;
  placeholder?: string;
  required?: boolean;
  ensureUser?: boolean;
  showProfilePicture?: boolean;
  profilePictureSize?: number;
}

export interface IJsonSchema {
  $schema?: string;
  $id?: string;
  $ref?: string;
  title?: string;
  type?: string | string[];
  properties?: { [name: string]: IJsonSchema };
  required?: string[];
  items?: IJsonSchema | IJsonSchema[];
  enum?: unknown[];
  const?: unknown;
  format?: string;
  default?: unknown;
  description?: string;
  minimum?: number;
  maximum?: number;
  minLength?: number;
  maxLength?: number;
  pattern?: string;
  minItems?: number;
  maxItems?: number;
  additionalProperties?: boolean | IJsonSchema;
  'x-control'?: string;
  'x-peoplePicker'?: IPeoplePickerConfig;
  [keyword: string]: unknown;
}

export interface ISchemaPropertyInfo {
  path: string;
  title: string;
  type: string;
  required: boolean;
  format?: string;
  description?: string;
  control?: string;
  peoplePicker?: IPeoplePickerConfig;
}

export interface IFieldOverride {
  name: string;
  label?: string;
  type?: string;
  choices?: string;
  requirement?: string;
  required?: boolean;
  hidden?: boolean;
}

export interface ISchemaDrivenFormProps {
  context: WebPartContext;
  libraryTitle: string;
  schemaFileServerRelativeUrl: string;
  submissionLibraryId: string;
  fieldOverrides?: IFieldOverride[];
}