// 打包給瀏覽器用的 Anthropic 官方 SDK 入口（由 tools/vendor.js 以 esbuild 產生 vendor/anthropic/anthropic-sdk.min.js）
import Anthropic from '@anthropic-ai/sdk';
globalThis.AnthropicSDK = Anthropic;
