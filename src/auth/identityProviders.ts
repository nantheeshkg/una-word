/**
 * Identity Providers enum — matches Una's IdentityProvider utility.
 */
const IdentityProvider = Object.freeze({
    microsoft: 'microsoft',
    google: 'google',
} as const)

export type IdentityProviderType = typeof IdentityProvider[keyof typeof IdentityProvider]

export default IdentityProvider
