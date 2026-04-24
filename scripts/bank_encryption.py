from base64 import b64decode, b64encode
from pathlib import Path
import os

from Crypto.Cipher import AES
from Crypto.Protocol.KDF import PBKDF2
from Crypto.Hash import HMAC, SHA1
from dotenv import load_dotenv

load_dotenv(Path(__file__).resolve().parent.parent / ".env")
_ENCRYPT_KEY = os.getenv("ENCRYPTION_KEY")


def _derive_key_and_iv() -> tuple[bytes, bytes]:
    """Derive encryption key and IV from the encryption key using PBKDF2."""
    encrypt_key = _ENCRYPT_KEY
    salt = b'\x49\x76\x61\x6e\x20\x4d\x65\x64\x76\x65\x64\x65\x76'
    
    key_iv = PBKDF2(
        password=encrypt_key.encode('utf-8'),
        salt=salt,
        dkLen=48,
        count=1000,
        prf=lambda p, s: HMAC.new(p, s, SHA1).digest()
    )
    key = key_iv[:32]
    iv = key_iv[32:]
    
    return key, iv


def data_encrypt(plaintext: str) -> str:
    key, iv = _derive_key_and_iv()
    
    # Convert plaintext to bytes (UTF-16LE without BOM to match C# Encoding.Unicode)
    plaintext_bytes = plaintext.encode('utf-16-le')
    
    # Add PKCS7 padding
    pad_len = 16 - (len(plaintext_bytes) % 16)
    padded = plaintext_bytes + bytes([pad_len] * pad_len)
    
    # Encrypt
    cipher = AES.new(key, AES.MODE_CBC, iv)
    encrypted = cipher.encrypt(padded)
    
    # Base64 encode
    token = b64encode(encrypted).decode('utf-8')
    
    return token


def data_decrypt(token: str) -> str:
    key, iv = _derive_key_and_iv()
    
    token = token.replace(" ", "+")
    cipher_bytes = b64decode(token)

    # Decrypt
    cipher = AES.new(key, AES.MODE_CBC, iv)
    decrypted = cipher.decrypt(cipher_bytes)

    # Unpad the decrypted data
    pad_len = decrypted[-1]
    decrypted = decrypted[:-pad_len]

    return decrypted.decode('utf-16-le')


if __name__ == '__main__':
    # Test encrypting "00152"
    # print("=== Encrypt '4006159143' ===\n")
    # original_text = "4006159143"
    # encrypted_token = data_encrypt(original_text)
    # print(f"Original text: {original_text}")
    # print(f"Encrypted token: {encrypted_token}")
    
    # # Expected token from C# system
    # expected_token = "ZDPjzIo0tMRRVqLZ/VrN1RUX37mVLqXcYsMETBQRUno="
    # print(f"Expected token:  {expected_token}")
    # print(f"Match: {encrypted_token == expected_token}")
    
    # # Verify round-trip
    # print("\n=== Round-trip Test ===\n")
    # decrypted = data_decrypt(encrypted_token)
    # print(f"Decrypted back: '{decrypted}'")
    # print(f"Round-trip success: {decrypted == original_text}")
    
    # # Test decrypting existing database token
    # print("\n=== Decrypt Existing Database Token ===\n")
    # db_token = "ZDPjzIo0tMRRVqLZ/VrN1RUX37mVLqXcYsMETBQRUno="
    # decrypted_db = data_decrypt(db_token)
    # print(f"Database token: {db_token}")
    # print(f"Decrypts to: '{decrypted_db}'")
    
    encrypted = "guQQQDIma9hIyedbmRd/tPorhSp+RBND92rhczFP32M="
    decrypted = data_decrypt(encrypted)
    print(f"Decrypted: {decrypted}")