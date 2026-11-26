
import * as React from 'react';
import { useCallback, useMemo, useRef, useState } from 'react';

import { ISchemaDrivenFormProps } from '../models/ISchemaDrivenFormProps';
import { SharePointSchemaWriter } from '../services/SharePointSchemaWriter';
import { useFormSchema } from './hooks/useFormSchema';
import FormBuilder from './builder/FormBuilder';
import SchemaDrivenForm from './SchemaDrivenForm';
import { parseDefinition } from './Utilis/Formfull';

type Mode = 'fill' | 'edit';

interface IBuilderHostProps {
  props: ISchemaDrivenFormProps;
  onSaved: () => void;
  onClose: () => void;
}

const BuilderHost: React.FC<IBuilderHostProps> = ({
  props,
  onSaved,
  onClose
}) => {
  const { context, schemaFileServerRelativeUrl } = props;

  const {
    loading,
    raw,
    error
  } = useFormSchema(context, schemaFileServerRelativeUrl);

  const writer = useMemo(
    () => new SharePointSchemaWriter(context),
    [context]
  );

  const save = useCallback(async (json: string): Promise<void> => {
    await writer.write(schemaFileServerRelativeUrl, json);
    onSaved();
  }, [writer, schemaFileServerRelativeUrl, onSaved]);

  if (loading) {
    return <p>Loading the schema...</p>;
  }

  if (error || !raw) {
    return (
      <div role="alert">
        {error || 'The schema could not be loaded.'}
      </div>
    );
  }

  return (
    <FormBuilder
      schema={raw}
      parse={parseDefinition}
      onSave={save}
      onClose={onClose}
    />
  );
};

const SchemaDrivenFormShell: React.FC<ISchemaDrivenFormProps> = (props) => {
  const [mode, setMode] = useState<Mode>('fill');
  const [formVersion, setFormVersion] = useState(0);

  const savedRef = useRef(false);

  const canEdit = useMemo(() => {
    const legacy = (
      props.context.pageContext as unknown as {
        legacyPageContext?: { isSiteAdmin?: boolean };
      }
    ).legacyPageContext;

    return legacy?.isSiteAdmin === true;
  }, [props.context]);

  const onSaved = useCallback(() => {
    savedRef.current = true;
  }, []);

  const onClose = useCallback(() => {
    const wasSaved = savedRef.current;

    savedRef.current = false;
    setMode('fill');

    if (wasSaved) {
      setFormVersion((current) => current + 1);
    }
  }, []);

  const openBuilder = useCallback(() => {
    savedRef.current = false;
    setMode('edit');
  }, []);

  if (mode === 'edit') {
    return (
      <BuilderHost
        props={props}
        onSaved={onSaved}
        onClose={onClose}
      />
    );
  }

  return (
    <div>
      {canEdit && (
        <div style={{ textAlign: 'right', marginBottom: 8 }}>
          <button type="button" onClick={openBuilder}>
            Edit form
          </button>
        </div>
      )}

      <SchemaDrivenForm
        key={formVersion}
        {...props}
      />
    </div>
  );
};

export default React.memo(SchemaDrivenFormShell);
