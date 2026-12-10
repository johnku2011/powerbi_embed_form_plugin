import type { FormField, FormSchema, ValidationResult } from "./types";

function isEmptyValue(field: FormField, value: unknown): boolean {
  if (value === null || value === undefined) return true;
  if (field.kind === "multichoice") {
    return !Array.isArray(value) || value.length === 0;
  }
  if (field.kind === "boolean") {
    return false;
  }
  if (typeof value === "string") {
    return value.trim().length === 0;
  }
  return false;
}

export function validateSubmission(
  schema: FormSchema,
  values: Record<string, unknown>
): ValidationResult {
  const errors: Record<string, string> = {};

  for (const field of schema.fields) {
    if (field.readOnly) continue;
    const raw = values[field.internalName];

    if (field.required && isEmptyValue(field, raw)) {
      errors[field.internalName] = `${field.title} is required.`;
      continue;
    }

    if (isEmptyValue(field, raw)) {
      continue;
    }

    if (field.kind === "text" || field.kind === "multiline") {
      const text = String(raw);
      if (field.maxLength && text.length > field.maxLength) {
        errors[field.internalName] = `${field.title} must be at most ${field.maxLength} characters.`;
      }
    } else if (field.kind === "number" || field.kind === "currency") {
      const num = typeof raw === "number" ? raw : Number(raw);
      if (Number.isNaN(num)) {
        errors[field.internalName] = `${field.title} must be a valid number.`;
      } else {
        if (field.min !== undefined && num < field.min) {
          errors[field.internalName] = `${field.title} must be at least ${field.min}.`;
        }
        if (field.max !== undefined && num > field.max) {
          errors[field.internalName] = `${field.title} must be at most ${field.max}.`;
        }
      }
    } else if (field.kind === "choice") {
      if (field.choices && field.choices.length > 0 && !field.choices.includes(String(raw))) {
        errors[field.internalName] = `${field.title} must be a valid option.`;
      }
    } else if (field.kind === "multichoice") {
      if (!Array.isArray(raw)) {
        errors[field.internalName] = `${field.title} must be a list of options.`;
      } else if (field.choices && field.choices.length > 0) {
        const invalid = raw.find((item) => !field.choices!.includes(String(item)));
        if (invalid !== undefined) {
          errors[field.internalName] = `${field.title} contains an invalid option.`;
        }
      }
    } else if (field.kind === "url") {
      try {
        const parsed = new URL(String(raw));
        if (parsed.protocol !== "https:" && parsed.protocol !== "http:") {
          errors[field.internalName] = `${field.title} must be a valid URL.`;
        }
      } catch {
        errors[field.internalName] = `${field.title} must be a valid URL.`;
      }
    }
  }

  return {
    valid: Object.keys(errors).length === 0,
    errors,
  };
}
