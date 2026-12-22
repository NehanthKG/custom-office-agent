export interface ToolSchema {
  type: "object" | "array" | "string" | "boolean" | "number" | "integer";
  description?: string;
  properties?: Record<string, ToolSchema>;
  required?: readonly string[];
  additionalProperties?: boolean;
  items?: ToolSchema;
  enum?: readonly string[];
  minItems?: number;
  maxItems?: number;
  maxLength?: number;
  minimum?: number;
  maximum?: number;
  exclusiveMinimum?: number;
}

export interface OfficeToolDefinition {
  type: "function";
  function: { name: string; description: string; parameters: ToolSchema };
}

export interface CurrentContent {
  scope: "document" | "slide" | "message" | "draft";
  text: string;
  truncated: boolean;
}

export function functionTool(
  name: string, description: string, properties: Record<string, ToolSchema> = {}, required: string[] = []
): OfficeToolDefinition {
  return {
    type: "function",
    function: { name, description, parameters: { type: "object", properties, required, additionalProperties: false } },
  };
}

export function readCurrentContentTool(description: string): OfficeToolDefinition {
  return functionTool("read_current_content", description);
}

export function insertTextTool(
  description: string, locations: readonly ("start" | "end" | "before_selection" | "after_selection")[]
): OfficeToolDefinition {
  return functionTool("insert_text", description, {
    text: { type: "string", description: "Plain text to insert." },
    location: { type: "string", enum: locations },
  }, ["text", "location"]);
}

export function insertTableTool(
  description: string, limits: { rows: number; columns: number; cellLength?: number },
  targetProperties: Record<string, ToolSchema> = {}, requiredTarget: string[] = []
): OfficeToolDefinition {
  return functionTool("insert_table", description, {
    ...targetProperties,
    rows: {
      type: "array",
      description: "Rectangular table contents, including a header row when appropriate.",
      minItems: 1,
      maxItems: limits.rows,
      items: {
        type: "array", minItems: 1, maxItems: limits.columns,
        items: { type: "string", ...(limits.cellLength === undefined ? {} : { maxLength: limits.cellLength }) },
      },
    },
  }, ["rows", ...requiredTarget]);
}

export function validateToolValue(value: unknown, schema: ToolSchema, path = "arguments"): void {
  function invalid(expected: string): never {
    throw new Error(`${path} ${expected}.`);
  }

  switch (schema.type) {
    case "object": {
      if (value === null || typeof value !== "object" || Array.isArray(value)) invalid("must be an object");
      const fields = value as Record<string, unknown>;
      const properties = schema.properties ?? {};
      for (const key of schema.required ?? []) {
        if (!Object.prototype.hasOwnProperty.call(fields, key)) invalid(`is missing "${key}"`);
      }
      for (const [key, field] of Object.entries(fields)) {
        if (Object.prototype.hasOwnProperty.call(properties, key)) {
          validateToolValue(field, properties[key], `${path}.${key}`);
        } else if (schema.additionalProperties === false) {
          invalid(`does not accept "${key}"`);
        }
      }
      break;
    }
    case "array":
      if (!Array.isArray(value)) throw new Error(`${path} must be an array.`);
      if (schema.minItems !== undefined && value.length < schema.minItems) invalid(`must have at least ${schema.minItems} items`);
      if (schema.maxItems !== undefined && value.length > schema.maxItems) invalid(`must have at most ${schema.maxItems} items`);
      if (schema.items) value.forEach((item, index) => validateToolValue(item, schema.items!, `${path}[${index}]`));
      break;
    case "string":
      if (typeof value !== "string") throw new Error(`${path} must be a string.`);
      if (schema.enum && !schema.enum.includes(value)) invalid(`must be one of ${schema.enum.join(", ")}`);
      if (schema.maxLength !== undefined && value.length > schema.maxLength) invalid(`must have at most ${schema.maxLength} characters`);
      break;
    case "boolean":
      if (typeof value !== "boolean") invalid("must be a boolean");
      break;
    case "number":
    case "integer":
      if (typeof value !== "number" || !Number.isFinite(value) || (schema.type === "integer" && !Number.isInteger(value))) {
        throw new Error(`${path} must be a finite ${schema.type}.`);
      }
      if (schema.minimum !== undefined && value < schema.minimum) invalid(`must be at least ${schema.minimum}`);
      if (schema.maximum !== undefined && value > schema.maximum) invalid(`must be at most ${schema.maximum}`);
      if (schema.exclusiveMinimum !== undefined && value <= schema.exclusiveMinimum) invalid(`must be greater than ${schema.exclusiveMinimum}`);
      break;
  }
}
