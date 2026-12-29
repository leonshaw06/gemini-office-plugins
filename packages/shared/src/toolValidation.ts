import type { JsonSchemaProperty, ToolDefinition } from './types.js';

const NORMAL_TOOL_FINISH_REASONS = new Set([
  'STOP',
  'TOOL_CALLS',
  'FUNCTION_CALL',
  'END_TURN',
  'TOOL_USE',
  'STOP_SEQUENCE',
]);

const TRUNCATED_OR_ABNORMAL_FINISH_REASONS = new Set([
  'MAX_TOKENS',
  'LENGTH',
  'MALFORMED_FUNCTION_CALL',
  'UNEXPECTED_TOOL_CALL',
  'CONTENT_FILTER',
  'SAFETY',
  'RECITATION',
  'PROHIBITED_CONTENT',
  'SPII',
  'BLOCKLIST',
  'MODEL_ARMOR',
  'OTHER',
]);

export function isTruncatedOrAbnormalFinishReason(finishReason?: string): boolean {
  if (!finishReason) return false;
  return TRUNCATED_OR_ABNORMAL_FINISH_REASONS.has(finishReason.trim().toUpperCase());
}

/**
 * Checks whether a provider finishReason represents a complete, non-truncated turn
 * safe for executing emitted tool calls.
 */
export function isValidToolCallFinishReason(finishReason?: string): boolean {
  if (!finishReason || !finishReason.trim()) return false;
  return NORMAL_TOOL_FINISH_REASONS.has(finishReason.trim().toUpperCase());
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function validateValueAgainstProperty(
  value: unknown,
  prop: JsonSchemaProperty,
  fieldPath: string,
  allowMixedCellScalar: boolean,
): string | null {
  if (value === undefined || value === null) {
    return `参数 ${fieldPath} 不能为空`;
  }

  if (prop.enum && prop.enum.length > 0) {
    if (typeof value !== 'string' || !prop.enum.includes(value)) {
      return `参数 ${fieldPath} 必须是以下允许值之一：${prop.enum.join(' / ')}（收到 ${JSON.stringify(value)}）`;
    }
    return null;
  }

  switch (prop.type) {
    case 'string':
      if (typeof value === 'string') return null;
      if (
        allowMixedCellScalar &&
        (typeof value === 'number' || typeof value === 'boolean')
      ) {
        return null;
      }
      return `参数 ${fieldPath} 必须为字符串`;

    case 'boolean':
      if (typeof value !== 'boolean') {
        return `参数 ${fieldPath} 必须为布尔值`;
      }
      return null;

    case 'number':
      if (typeof value !== 'number' || !Number.isFinite(value)) {
        return `参数 ${fieldPath} 必须为有限数字`;
      }
      return null;

    case 'integer':
      if (typeof value !== 'number' || !Number.isInteger(value)) {
        return `参数 ${fieldPath} 必须为整数`;
      }
      return null;

    case 'array': {
      if (!Array.isArray(value)) {
        return `参数 ${fieldPath} 必须为数组`;
      }
      if (prop.items) {
        for (let i = 0; i < value.length; i++) {
          const item = value[i];
          if (allowMixedCellScalar && (item === null || item === undefined)) {
            continue;
          }
          const err = validateValueAgainstProperty(
            item,
            prop.items,
            `${fieldPath}[${i}]`,
            allowMixedCellScalar,
          );
          if (err) return err;
        }
      }
      return null;
    }

    case 'object': {
      if (!isPlainObject(value)) {
        return `参数 ${fieldPath} 必须为对象`;
      }
      if ('_raw' in value) {
        return `参数 ${fieldPath} 包含未解析的原始文本（可能被截断）`;
      }
      if (prop.required) {
        for (const reqKey of prop.required) {
          if (value[reqKey] === undefined || value[reqKey] === null) {
            return `参数 ${fieldPath}.${reqKey} 为必填项`;
          }
        }
      }
      if (prop.properties) {
        for (const [k, subSchema] of Object.entries(prop.properties)) {
          if (value[k] === undefined) continue;
          const err = validateValueAgainstProperty(
            value[k],
            subSchema,
            `${fieldPath}.${k}`,
            false,
          );
          if (err) return err;
        }
      }
      return null;
    }

    default:
      return null;
  }
}

export type ToolArgsValidationResult =
  | { ok: true; args: Record<string, unknown> }
  | { ok: false; error: string };

const MIXED_CELL_ARRAY_FIELDS: Record<string, Set<string>> = {
  excel_write_range: new Set(['data']),
  word_insert_table: new Set(['rows', 'headers']),
  word_edit_table: new Set(['values']),
  ppt_add_table: new Set(['rows', 'headers']),
};

export function validateToolCallArgs(
  def: ToolDefinition,
  rawArgs: unknown,
): ToolArgsValidationResult {
  if (!isPlainObject(rawArgs)) {
    return { ok: false, error: `工具 ${def.name} 的参数必须是 JSON 对象` };
  }
  if ('_raw' in rawArgs) {
    return {
      ok: false,
      error: `工具 ${def.name} 的参数 JSON 解析失败或被截断（含 _raw），已阻止执行`,
    };
  }

  const schema = def.parameters;
  if (!schema || schema.type !== 'object') {
    return { ok: true, args: { ...rawArgs } };
  }

  if (Array.isArray(schema.required)) {
    for (const reqKey of schema.required) {
      if (rawArgs[reqKey] === undefined || rawArgs[reqKey] === null) {
        return {
          ok: false,
          error: `工具 ${def.name} 缺少必填参数「${reqKey}」`,
        };
      }
    }
  }

  const mixedFields = MIXED_CELL_ARRAY_FIELDS[def.name];
  const declaredProps = schema.properties ? Object.keys(schema.properties) : [];
  if (schema.properties && declaredProps.length > 0) {
    const unknownKeys = Object.keys(rawArgs).filter(
      (k) => !Object.prototype.hasOwnProperty.call(schema.properties, k),
    );
    if (unknownKeys.length > 0 && schema.additionalProperties === false) {
      return {
        ok: false,
        error: `工具 ${def.name} 包含未声明参数：${unknownKeys.join(', ')}`,
      };
    }

    const sanitizedArgs: Record<string, unknown> = {};
    for (const [key, propSchema] of Object.entries(schema.properties)) {
      if (rawArgs[key] === undefined) continue;
      const err = validateValueAgainstProperty(
        rawArgs[key],
        propSchema,
        key,
        Boolean(mixedFields?.has(key)),
      );
      if (err) {
        return { ok: false, error: `工具 ${def.name} 参数校验失败：${err}` };
      }
      sanitizedArgs[key] = rawArgs[key];
    }
    return { ok: true, args: sanitizedArgs };
  }

  return { ok: true, args: { ...rawArgs } };
}
