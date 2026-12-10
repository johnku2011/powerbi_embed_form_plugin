import React, { useEffect, useMemo, useState } from "react";
import { validateSubmission, type FormSchema } from "@easyform/shared";
import type { VisualBindings } from "../dataExtractor";
import { ApiValidationError, EasyFormApiClient } from "../apiClient";
import { FieldRenderer } from "./FieldRenderer";

export interface EasyFormAppProps {
  bindings: VisualBindings;
  headerTitle: string;
  submitButtonLabel: string;
  showContextBanner: boolean;
}

function buildInitialValues(
  schema: FormSchema,
  existing?: Record<string, unknown>
): Record<string, unknown> {
  const initial: Record<string, unknown> = {};
  for (const field of schema.fields) {
    if (existing && field.internalName in existing) {
      initial[field.internalName] = existing[field.internalName];
    } else if (field.defaultValue !== undefined && field.defaultValue !== null) {
      initial[field.internalName] = field.defaultValue;
    } else if (field.kind === "multichoice") {
      initial[field.internalName] = [];
    } else if (field.kind === "boolean") {
      initial[field.internalName] = false;
    } else {
      initial[field.internalName] = "";
    }
  }
  return initial;
}

export const EasyFormApp: React.FC<EasyFormAppProps> = ({
  bindings,
  headerTitle,
  submitButtonLabel,
  showContextBanner,
}) => {
  const [schema, setSchema] = useState<FormSchema | null>(null);
  const [values, setValues] = useState<Record<string, unknown>>({});
  const [existingItemId, setExistingItemId] = useState<number | undefined>(undefined);
  const [fieldErrors, setFieldErrors] = useState<Record<string, string>>({});
  const [loading, setLoading] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [errorBanner, setErrorBanner] = useState<string | null>(null);
  const [successBanner, setSuccessBanner] = useState<string | null>(null);

  const client = useMemo(
    () => (bindings.apiBaseUrl ? new EasyFormApiClient(bindings.apiBaseUrl) : null),
    [bindings.apiBaseUrl]
  );

  useEffect(() => {
    let cancelled = false;
    setSuccessBanner(null);
    setErrorBanner(null);
    setFieldErrors({});

    if (!client || !bindings.listUrl) {
      setSchema(null);
      return;
    }

    setLoading(true);
    (async () => {
      try {
        const fetchedSchema = await client.fetchSchema(bindings.listUrl, bindings.recordKeyField);
        let existingValues: Record<string, unknown> | undefined;
        let foundId: number | undefined;

        if (bindings.recordKeyValue && bindings.formMode !== "create") {
          const lookup = await client.lookupItem(
            bindings.listUrl,
            bindings.recordKeyField,
            bindings.recordKeyValue
          );
          if (lookup.found) {
            existingValues = lookup.values;
            foundId = lookup.itemId;
          }
        }

        if (!cancelled) {
          setSchema(fetchedSchema);
          setExistingItemId(foundId);
          setValues(buildInitialValues(fetchedSchema, existingValues));
        }
      } catch (err) {
        if (!cancelled) {
          setSchema(null);
          setErrorBanner(err instanceof Error ? err.message : "Failed to load SharePoint form.");
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [client, bindings.listUrl, bindings.recordKeyField, bindings.recordKeyValue, bindings.formMode]);

  const handleChange = (internalName: string, nextValue: unknown) => {
    setValues((prev) => ({ ...prev, [internalName]: nextValue }));
    setFieldErrors((prev) => {
      if (!prev[internalName]) return prev;
      const copy = { ...prev };
      delete copy[internalName];
      return copy;
    });
    setSuccessBanner(null);
  };

  const handleSubmit = async () => {
    if (!client || !schema) return;
    setErrorBanner(null);
    setSuccessBanner(null);

    const validation = validateSubmission(schema, values);
    if (!validation.valid) {
      setFieldErrors(validation.errors);
      return;
    }

    setSubmitting(true);
    try {
      const result = await client.submitForm({
        listUrl: bindings.listUrl,
        mode: bindings.formMode,
        recordKeyField: bindings.recordKeyField,
        recordKeyValue: bindings.recordKeyValue || undefined,
        currentUser: bindings.currentUser || undefined,
        contextValues: bindings.contextValues,
        values,
      });
      if (bindings.recordKeyValue && bindings.formMode !== "create") {
        setExistingItemId(result.itemId);
      } else {
        setExistingItemId(undefined);
        setValues(buildInitialValues(schema));
      }
      setSuccessBanner(
        `Saved to "${result.listTitle}" (${result.action}, Item #${result.itemId}).`
      );
    } catch (err) {
      if (err instanceof ApiValidationError) {
        setFieldErrors(err.fieldErrors);
      } else {
        setErrorBanner(err instanceof Error ? err.message : "Submission failed.");
      }
    } finally {
      setSubmitting(false);
    }
  };

  if (!bindings.apiBaseUrl || !bindings.listUrl) {
    return (
      <div className="ef-container ef-empty">
        <h3>Easyform Setup Required</h3>
        <p>
          1. Set <strong>API Base URL (HTTPS)</strong> in the Formatting pane.<br />
          2. Bind your RLS-filtered <strong>SharePoint List URL</strong> field (or set a Fallback URL).
        </p>
      </div>
    );
  }

  return (
    <div className="ef-container">
      <div className="ef-header">
        <h3 className="ef-title">{headerTitle || schema?.listTitle || "SharePoint Form"}</h3>
        <span className={`ef-badge ${existingItemId ? "ef-badge-update" : "ef-badge-new"}`}>
          {existingItemId ? `Editing #${existingItemId}` : "New Response"}
        </span>
      </div>

      {showContextBanner &&
        (bindings.recordKeyValue ||
          bindings.currentUser ||
          Object.keys(bindings.contextValues).length > 0) && (
          <div className="ef-context">
            {bindings.recordKeyValue && (
              <span>
                <strong>Record:</strong> {bindings.recordKeyValue}
              </span>
            )}
            {bindings.currentUser && (
              <span>
                <strong>User:</strong> {bindings.currentUser}
              </span>
            )}
            {Object.entries(bindings.contextValues).map(([k, v]) => (
              <span key={k}>
                <strong>{k}:</strong> {String(v ?? "")}
              </span>
            ))}
          </div>
        )}

      {bindings.rowCount > 1 && (
        <div className="ef-banner ef-banner-warn">
          Multiple RLS rows are currently in scope ({bindings.rowCount}). Select a single row/slicer
          value to target one record—currently showing the first row.
        </div>
      )}

      {loading && <div className="ef-status">Loading SharePoint List fields...</div>}
      {errorBanner && <div className="ef-banner ef-banner-error">{errorBanner}</div>}
      {successBanner && <div className="ef-banner ef-banner-success">{successBanner}</div>}

      {schema && !loading && (
        <div className="ef-form-body">
          {schema.fields.map((field) => (
            <FieldRenderer
              key={field.internalName}
              field={field}
              value={values[field.internalName]}
              error={fieldErrors[field.internalName]}
              disabled={submitting}
              onChange={handleChange}
            />
          ))}

          <div className="ef-actions">
            <button
              type="button"
              className="ef-submit-btn"
              disabled={submitting}
              onClick={handleSubmit}
            >
              {submitting ? "Saving..." : submitButtonLabel || "Submit Response"}
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
