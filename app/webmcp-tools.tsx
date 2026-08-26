'use client';

import { useWebMCP } from 'use-webmcp-tool';

export type ToolDefinition = {
  name: string;
  description: string;
  readOnly?: boolean;
  schema?: Record<string, unknown>;
  execute: (args: Record<string, unknown>) => unknown | Promise<unknown>;
};

function RegisteredTool({ tool }: { tool: ToolDefinition }) {
  useWebMCP({
    name: tool.name,
    description: tool.description,
    inputSchema: tool.schema ?? { type: 'object', properties: {}, additionalProperties: false },
    annotations: { readOnlyHint: tool.readOnly ?? false, untrustedContentHint: true },
    execute: tool.execute,
  });
  return null;
}

export function WebMCPTools({ tools }: { tools: ToolDefinition[] }) {
  return <>{tools.map((tool) => <RegisteredTool key={tool.name} tool={tool} />)}</>;
}
