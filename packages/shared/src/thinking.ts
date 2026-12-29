import type { ProviderKind, ThinkingLevel } from './types.js';

export type ThinkingTransportMode =
  | 'gemini-level'
  | 'gemini-budget'
  | 'openai-effort'
  | 'anthropic-budget'
  | 'always-on'
  | 'none';

export interface ModelThinkingCapability {
  supported: boolean;
  mode: ThinkingTransportMode;
  levels: ThinkingLevel[];
  defaultLevel: ThinkingLevel;
  hint: string;
}

export const THINKING_LEVEL_LABELS: Record<ThinkingLevel, string> = {
  off: '关闭（不思考 / 最快）',
  minimal: '极速思考 (Minimal)',
  low: '轻量推理 (Low)',
  medium: '均衡推理 (Medium)',
  high: '深度推理 (High)',
  xhigh: '极限推理 (XHigh)',
};

/**
 * Resolves exact thinking depth capabilities for a given provider + model ID
 * so the UI only offers supported levels and the backend sends the right wire parameter
 * (thinkingLevel vs thinkingBudget vs reasoning_effort vs Anthropic budget_tokens).
 */
export function getModelThinkingCapability(
  providerKind: ProviderKind,
  modelId: string,
): ModelThinkingCapability {
  const id = (modelId || '').trim().toLowerCase();

  if (providerKind === 'gemini') {
    // Gemini 2.0 / 1.5 legacy non-thinking models (except explicit -thinking variants)
    if (/(^|\/)gemini-(1\.5|2\.0)-/.test(id) && !id.includes('thinking')) {
      return {
        supported: false,
        mode: 'none',
        levels: ['off'],
        defaultLevel: 'off',
        hint: '该旧版 Gemini 模型不支持思考深度调节',
      };
    }

    // Gemini 2.5 series uses thinkingBudget (tokens) instead of thinkingLevel
    if (/gemini-2\.5/.test(id)) {
      if (id.includes('pro')) {
        return {
          supported: true,
          mode: 'gemini-budget',
          levels: ['low', 'medium', 'high'],
          defaultLevel: 'medium',
          hint: 'Gemini 2.5 Pro 自动映射为 thinkingBudget（不可完全关闭）',
        };
      }
      return {
        supported: true,
        mode: 'gemini-budget',
        levels: ['off', 'minimal', 'low', 'medium', 'high'],
        defaultLevel: 'medium',
        hint: 'Gemini 2.5 Flash 自动映射为 thinkingBudget（含 0 关闭）',
      };
    }

    // Gemini Helium supports minimal / low / medium / high / xhigh
    if (id.includes('helium')) {
      return {
        supported: true,
        mode: 'gemini-level',
        levels: ['minimal', 'low', 'medium', 'high', 'xhigh'],
        defaultLevel: 'high',
        hint: 'Gemini Helium 原生支持 Minimal ~ XHigh 五档思考深度',
      };
    }

    // Gemini 4 Neon / Hydrogen / Carbon
    if (/gemini-4|neon|hydrogen|carbon/.test(id)) {
      return {
        supported: true,
        mode: 'gemini-level',
        levels: ['low', 'medium', 'high', 'xhigh'],
        defaultLevel: 'high',
        hint: 'Gemini 4 系列原生支持 Low ~ XHigh 四档思考深度',
      };
    }

    // Gemini 3.x / 3.5 Flash & Flash-Lite
    if (/gemini-3(\.\d+)?-flash/.test(id) || id.includes('flash-lite')) {
      return {
        supported: true,
        mode: 'gemini-level',
        levels: ['minimal', 'low', 'medium', 'high'],
        defaultLevel: 'medium',
        hint: 'Gemini 3 / 3.5 Flash 与 Flash-Lite 系列原生支持 Minimal ~ High 思考深度',
      };
    }

    // Gemini 3.x Pro or newer generic Gemini models
    if (/gemini-3/.test(id)) {
      return {
        supported: true,
        mode: 'gemini-level',
        levels: ['low', 'medium', 'high'],
        defaultLevel: 'high',
        hint: 'Gemini 3 Pro 系列原生支持 Low ~ High 思考深度',
      };
    }

    // Unknown / custom Gemini model ID: expose full modern levels with backend auto-fallback
    return {
      supported: true,
      mode: 'gemini-level',
      levels: ['off', 'minimal', 'low', 'medium', 'high', 'xhigh'],
      defaultLevel: 'medium',
      hint: '按 Gemini thinkingLevel 透传（若模型不支持特定档位会自动降级）',
    };
  }

  if (providerKind === 'openai-compatible') {
    if (/deepseek-reasoner|deepseek-r1|qwq/.test(id)) {
      return {
        supported: false,
        mode: 'always-on',
        levels: ['high'],
        defaultLevel: 'high',
        hint: '该推理模型默认固定开启深度思考（不支持档位切换）',
      };
    }
    if (/(^|\/)(o1|o3|o4|gpt-5)/.test(id)) {
      return {
        supported: true,
        mode: 'openai-effort',
        levels: ['low', 'medium', 'high'],
        defaultLevel: 'medium',
        hint: '通过 OpenAI reasoning_effort 传递推理深度',
      };
    }
    if (id.includes('gemini-')) {
      return {
        supported: true,
        mode: 'openai-effort',
        levels: ['minimal', 'low', 'medium', 'high'],
        defaultLevel: 'medium',
        hint: '通过兼容网关 reasoning_effort 传递推理深度',
      };
    }
    return {
      supported: false,
      mode: 'none',
      levels: ['off'],
      defaultLevel: 'off',
      hint: '该 OpenAI 兼容模型无需配置推理深度（如使用 o3/gpt-5 将自动开启）',
    };
  }

  if (providerKind === 'anthropic-compatible') {
    if (/claude-(3-7|3\.7|sonnet-4|opus-4|4)/.test(id)) {
      return {
        supported: true,
        mode: 'anthropic-budget',
        levels: ['off', 'low', 'medium', 'high'],
        defaultLevel: 'medium',
        hint: '映射为 Anthropic Extended Thinking (budget_tokens)',
      };
    }
    return {
      supported: false,
      mode: 'none',
      levels: ['off'],
      defaultLevel: 'off',
      hint: '当前 Claude 模型不支持 Extended Thinking',
    };
  }

  return {
    supported: false,
    mode: 'none',
    levels: ['off'],
    defaultLevel: 'off',
    hint: '',
  };
}

export function normalizeThinkingLevelForModel(
  providerKind: ProviderKind,
  modelId: string,
  requested: ThinkingLevel,
): ThinkingLevel {
  const cap = getModelThinkingCapability(providerKind, modelId);
  if (cap.levels.includes(requested)) return requested;
  // Map closest sensible level
  if (requested === 'off' && cap.levels.includes('minimal')) return 'minimal';
  if (requested === 'xhigh' && cap.levels.includes('high')) return 'high';
  if (requested === 'minimal' && cap.levels.includes('low')) return 'low';
  return cap.defaultLevel;
}
