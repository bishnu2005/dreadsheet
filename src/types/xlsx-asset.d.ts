/** An `.xlsx` import: a base64 `data:` URL (see the always-inline `asset` rule in next.config.ts). */
declare module "*.xlsx" {
  const dataUrl: string;
  export default dataUrl;
}
