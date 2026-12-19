/* global btoa, atob, Crypto, CryptoKey, globalThis, TextEncoder, TextDecoder, BufferSource */
import type { ApiSecrets, EncryptedVaultPayload } from "../types";

const PBKDF2_ITERATIONS = 310_000;

function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 1) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function getWebCrypto(): Crypto {
  if (typeof globalThis !== "undefined" && globalThis.crypto && globalThis.crypto.subtle) {
    return globalThis.crypto;
  }
  throw new Error("WebCrypto API indisponible dans cet environnement.");
}

async function deriveAesKey(
  password: string,
  salt: Uint8Array,
  iterations: number
): Promise<CryptoKey> {
  const cryptoApi = getWebCrypto();
  const encoder = new TextEncoder();
  const baseKey = await cryptoApi.subtle.importKey(
    "raw",
    encoder.encode(password),
    { name: "PBKDF2" },
    false,
    ["deriveKey"]
  );
  return cryptoApi.subtle.deriveKey(
    {
      name: "PBKDF2",
      salt: salt as BufferSource,
      iterations,
      hash: "SHA-256",
    },
    baseKey,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"]
  );
}

/**
 * Encrypts API credentials with AES-256-GCM using a key derived from the master password.
 */
export async function encryptSecrets(
  secrets: ApiSecrets,
  password: string
): Promise<EncryptedVaultPayload> {
  if (!password || password.length < 4) {
    throw new Error("Le mot de passe maître doit contenir au moins 4 caractères.");
  }
  const cryptoApi = getWebCrypto();
  const salt = cryptoApi.getRandomValues(new Uint8Array(16));
  const iv = cryptoApi.getRandomValues(new Uint8Array(12));
  const key = await deriveAesKey(password, salt, PBKDF2_ITERATIONS);

  const encoder = new TextEncoder();
  const plaintext = encoder.encode(JSON.stringify(secrets));
  const encrypted = await cryptoApi.subtle.encrypt(
    { name: "AES-GCM", iv: iv as BufferSource },
    key,
    plaintext
  );

  return {
    version: 1,
    saltBase64: bytesToBase64(salt),
    ivBase64: bytesToBase64(iv),
    ciphertextBase64: bytesToBase64(new Uint8Array(encrypted)),
    iterations: PBKDF2_ITERATIONS,
  };
}

/**
 * Decrypts previously encrypted API credentials. Throws a clear French error on wrong password.
 */
export async function decryptSecrets(
  payload: EncryptedVaultPayload,
  password: string
): Promise<ApiSecrets> {
  const cryptoApi = getWebCrypto();
  const salt = base64ToBytes(payload.saltBase64);
  const iv = base64ToBytes(payload.ivBase64);
  const ciphertext = base64ToBytes(payload.ciphertextBase64);
  const key = await deriveAesKey(password, salt, payload.iterations || PBKDF2_ITERATIONS);

  try {
    const decrypted = await cryptoApi.subtle.decrypt(
      { name: "AES-GCM", iv: iv as BufferSource },
      key,
      ciphertext as BufferSource
    );
    const decoder = new TextDecoder();
    return JSON.parse(decoder.decode(decrypted)) as ApiSecrets;
  } catch {
    throw new Error("Mot de passe maître incorrect ou coffre corrompu.");
  }
}
