window.__registeredTools = [];

Object.defineProperty(document, "modelContext", {
  configurable: true,
  value: {
    registerTool(tool, options) {
      window.__registeredTools.push(tool);
      options?.signal?.addEventListener("abort", () => {
        window.__registeredTools = window.__registeredTools.filter(
          (registered) => registered !== tool,
        );
      });
    },
  },
});
