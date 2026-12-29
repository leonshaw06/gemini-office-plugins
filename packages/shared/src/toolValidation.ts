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

function isNestedMixedCellField(toolName: string, fieldPath: string): boolean {
  if (toolName === 'ppt_generate_native_slides') {
    return /^slides\[\d+\]\.table\.(rows|headers)$/.test(fieldPath);
  }
  return false;
}

function validateValueAgainstProperty(
  value: unknown,
  prop: JsonSchemaProperty,
  fieldPath: string,
  allowMixedCellScalar: boolean,
  toolName: string,
): { error: string } | { error: null; value: unknown } {
  if (value === undefined || value === null) {
    return { error: `参数 ${fieldPath} 不能为空` };
  }

  if (prop.enum && prop.enum.length > 0) {
    if (typeof value !== 'string' || !prop.enum.includes(value)) {
      return {
        error: `参数 ${fieldPath} 必须是以下允许值之一：${prop.enum.join(' / ')}（收到 ${JSON.stringify(value)}）`,
      };
    }
    return { error: null, value };
  }

  switch (prop.type) {
    case 'string':
      if (typeof value === 'string') return { error: null, value };
      if (
        allowMixedCellScalar &&
        (typeof value === 'number' || typeof value === 'boolean')
      ) {
        return { error: null, value };
      }
      return { error: `参数 ${fieldPath} 必须为字符串` };

    case 'boolean':
      if (typeof value !== 'boolean') {
        return { error: `参数 ${fieldPath} 必须为布尔值` };
      }
      return { error: null, value };

    case 'number':
      if (typeof value !== 'number' || !Number.isFinite(value)) {
        return { error: `参数 ${fieldPath} 必须为有限数字` };
      }
      return { error: null, value };

    case 'integer':
      if (typeof value !== 'number' || !Number.isInteger(value)) {
        return { error: `参数 ${fieldPath} 必须为整数` };
      }
      return { error: null, value };

    case 'array': {
      if (!Array.isArray(value)) {
        return { error: `参数 ${fieldPath} 必须为数组` };
      }
      const nextMixed = allowMixedCellScalar || isNestedMixedCellField(toolName, fieldPath);
      if (prop.items) {
        const itemIsStructural = prop.items.type === 'array' || prop.items.type === 'object';
        const sanitizedItems: unknown[] = [];
        for (let i = 0; i < value.length; i++) {
          const item = value[i];
          if (nextMixed && !itemIsStructural && (item === null || item === undefined)) {
            sanitizedItems.push(item);
            continue;
          }
          const res = validateValueAgainstProperty(
            item,
            prop.items,
            `${fieldPath}[${i}]`,
            nextMixed,
            toolName,
          );
          if (res.error !== null) return res;
          sanitizedItems.push(res.value);
        }
        return { error: null, value: sanitizedItems };
      }
      return { error: null, value };
    }

    case 'object': {
      if (!isPlainObject(value)) {
        return { error: `参数 ${fieldPath} 必须为对象` };
      }
      if ('_raw' in value) {
        return { error: `参数 ${fieldPath} 包含未解析的原始文本（可能被截断）` };
      }
      const requiredSet = new Set(Array.isArray(prop.required) ? prop.required : []);
      for (const reqKey of requiredSet) {
        if (value[reqKey] === undefined || value[reqKey] === null) {
          return { error: `参数 ${fieldPath}.${reqKey} 为必填项` };
        }
      }
      if (prop.properties) {
        const sanitizedObj: Record<string, unknown> = { ...value };
        for (const [k, subSchema] of Object.entries(prop.properties)) {
          if (value[k] === undefined) continue;
          if (value[k] === null && !requiredSet.has(k)) {
            delete sanitizedObj[k];
            continue;
          }
          const subPath = `${fieldPath}.${k}`;
          const res = validateValueAgainstProperty(
            value[k],
            subSchema,
            subPath,
            isNestedMixedCellField(toolName, subPath),
            toolName,
          );
          if (res.error !== null) return res;
          sanitizedObj[k] = res.value;
        }
        return { error: null, value: sanitizedObj };
      }
      return { error: null, value };
    }

    default:
      return { error: null, value };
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

  const requiredSet = new Set(Array.isArray(schema.required) ? schema.required : []);
  for (const reqKey of requiredSet) {
    if (rawArgs[reqKey] === undefined || rawArgs[reqKey] === null) {
      return {
        ok: false,
        error: `工具 ${def.name} 缺少必填参数「${reqKey}」`,
      };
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
      if (rawArgs[key] === null && !requiredSet.has(key)) continue;
      const res = validateValueAgainstProperty(
        rawArgs[key],
        propSchema,
        key,
        Boolean(mixedFields?.has(key)),
        def.name,
      );
      if (res.error !== null) {
        return { ok: false, error: `工具 ${def.name} 参数校验失败：${res.error}` };
      }
      sanitizedArgs[key] = res.value;
    }
    return { ok: true, args: sanitizedArgs };
  }

  return { ok: true, args: { ...rawArgs } };
}
