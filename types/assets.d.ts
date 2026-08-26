declare module '*.wasm?url' {
  const url: string;
  export default url;
}

declare module '*.worker.js?url' {
  const url: string;
  export default url;
}

declare module '*.js?raw' {
  const source: string;
  export default source;
}

declare module '*.mjs?url' {
  const url: string;
  export default url;
}
