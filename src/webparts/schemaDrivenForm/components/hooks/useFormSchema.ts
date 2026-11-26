
import { useCallback, useEffect, useState } from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SharePointSchemaReader } from '../../services/SharePointSchemaReader';
import { IJsonSchema } from '../../models/ISchemaDrivenFormProps';

interface IState {
  loading: boolean;
  raw?: IJsonSchema;
  error?: string;
}

export function useFormSchema(
  context: WebPartContext,
  url: string
): IState & { reload: () => void } {
  const [state, setState] = useState<IState>({ loading: true });
  const [version, setVersion] = useState(0);

  useEffect(() => {
    let cancelled = false;

    if (!url || !url.trim()) {
      setState({
        loading: false,
        error: 'Schema file URL is empty.'
      });
      return;
    }

    setState({ loading: true });

    const reader = new SharePointSchemaReader(context);

    reader.read(url)
      .then((raw: IJsonSchema) => {
        if (!cancelled) {
          setState({ loading: false, raw });
        }
      })
      .catch((e: unknown) => {
        if (!cancelled) {
          setState({
            loading: false,
            error: e instanceof Error ? e.message : String(e)
          });
        }
      });

    return () => {
      cancelled = true;
    };
  }, [context, url, version]);

  const reload = useCallback((): void => {
    setVersion((current) => current + 1);
  }, []);

  return { ...state, reload };
}
