import React from "react";
import type { FormField } from "@easyform/shared";

interface FieldRendererProps {
  field: FormField;
  value: unknown;
  error?: string;
  disabled?: boolean;
  onChange: (internalName: string, nextValue: unknown) => void;
}

export const FieldRenderer: React.FC<FieldRendererProps> = ({
  field,
  value,
  error,
  disabled,
  onChange,
}) => {
  const id = `ef-field-${field.internalName}`;

  const renderControl = () => {
    switch (field.kind) {
      case "multiline":
        return (
          <textarea
            id={id}
            className="ef-input ef-textarea"
            rows={3}
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );

      case "number":
      case "currency":
        return (
          <input
            id={id}
            type="number"
            step={field.kind === "currency" ? "0.01" : "any"}
            min={field.min}
            max={field.max}
            className="ef-input"
            disabled={disabled}
            value={value === null || value === undefined ? "" : String(value)}
            onChange={(e) =>
              onChange(field.internalName, e.target.value === "" ? "" : Number(e.target.value))
            }
          />
        );

      case "choice":
        return (
          <select
            id={id}
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          >
            <option value="">-- Select --</option>
            {(field.choices ?? []).map((opt) => (
              <option key={opt} value={opt}>
                {opt}
              </option>
            ))}
          </select>
        );

      case "multichoice": {
        const selected = Array.isArray(value) ? value.map(String) : [];
        return (
          <div className="ef-checkbox-group">
            {(field.choices ?? []).map((opt) => {
              const checked = selected.includes(opt);
              return (
                <label key={opt} className="ef-checkbox-item">
                  <input
                    type="checkbox"
                    disabled={disabled}
                    checked={checked}
                    onChange={(e) => {
                      const next = e.target.checked
                        ? [...selected, opt]
                        : selected.filter((x) => x !== opt);
                      onChange(field.internalName, next);
                    }}
                  />
                  <span>{opt}</span>
                </label>
              );
            })}
          </div>
        );
      }

      case "date":
      case "datetime":
        return (
          <input
            id={id}
            type={field.kind === "datetime" ? "datetime-local" : "date"}
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );

      case "boolean":
        return (
          <label className="ef-checkbox-item">
            <input
              id={id}
              type="checkbox"
              disabled={disabled}
              checked={Boolean(value)}
              onChange={(e) => onChange(field.internalName, e.target.checked)}
            />
            <span>Yes</span>
          </label>
        );

      case "url":
        return (
          <input
            id={id}
            type="url"
            placeholder="https://..."
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );

      default:
        return (
          <input
            id={id}
            type="text"
            maxLength={field.maxLength}
            className="ef-input"
            disabled={disabled}
            value={String(value ?? "")}
            onChange={(e) => onChange(field.internalName, e.target.value)}
          />
        );
    }
  };

  return (
    <div className={`ef-field ${error ? "ef-field-error" : ""}`}>
      <label className="ef-label" htmlFor={id}>
        {field.title}
        {field.required && <span className="ef-required">*</span>}
      </label>
      {field.description && <div className="ef-help">{field.description}</div>}
      {renderControl()}
      {error && <div className="ef-error-text">{error}</div>}
    </div>
  );
};
