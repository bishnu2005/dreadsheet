/**
 * The public halves of the keys DreadSheet Pro licences are signed with
 * (base64url, 32 bytes each). A public key only checks signatures; it cannot
 * make one, so it is safe in the open source.
 *
 * The private half stays with the owner, outside this repository: see
 * "Licence keys" in docs/ARCHITECTURE.md and `npm run licence`. To change the
 * signing key, add the new public key first and keep the old one here for as
 * long as licences signed with it should work.
 */
export const LICENCE_PUBLIC_KEYS: readonly string[] = Object.freeze(["H4Tdnt4zQ9uodzBRFuH2_2jBnqz26sYCdhMM7G1Vw68"]);
