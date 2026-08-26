#!/usr/bin/env python3
"""
Configuration and Secrets Manager

Supports:
1. Azure Key Vault (Production / Cloud deployment)
2. Local .env file (Local development)
3. Direct Environment Variables & CLI arguments (Highest precedence)
"""

import os
import logging
from typing import Optional, Any
from dotenv import load_dotenv

# Load local .env file
load_dotenv()

logger = logging.getLogger("m365_config")


class SecretManager:
    """
    Unified secrets manager that reads from Azure Key Vault if configured,
    falling back to local environment variables (.env).
    """

    def __init__(self, key_vault_name: Optional[str] = None, vault_url: Optional[str] = None):
        self.key_vault_name = key_vault_name or os.getenv("AZURE_KEYVAULT_NAME") or os.getenv("KEY_VAULT_NAME")
        self.vault_url = vault_url or os.getenv("AZURE_KEYVAULT_URL") or os.getenv("KEY_VAULT_URL")

        if not self.vault_url and self.key_vault_name:
            self.vault_url = f"https://{self.key_vault_name}.vault.azure.net/"

        self.client = None
        self._init_key_vault()

    def _init_key_vault(self):
        """Initializes SecretClient if Azure Key Vault URL is configured."""
        if not self.vault_url:
            logger.debug("No Azure Key Vault configured. Using local environment variables / .env.")
            return

        try:
            from azure.identity import DefaultAzureCredential
            from azure.keyvault.secrets import SecretClient

            logger.info(f"Connecting to Azure Key Vault: {self.vault_url}")
            credential = DefaultAzureCredential()
            self.client = SecretClient(vault_url=self.vault_url, credential=credential)
            logger.info("Azure Key Vault SecretClient initialized successfully.")
        except Exception as e:
            logger.warning(
                f"Failed to initialize Azure Key Vault client ({e}). Falling back to local environment variables."
            )
            self.client = None

    def get(self, key: str, default: Optional[str] = None) -> Optional[str]:
        """
        Retrieves a secret/config value.
        Precedence:
        1. Azure Key Vault (if configured and secret exists)
        2. Environment variable / .env
        3. Default fallback value
        """
        # 1. Try Key Vault
        if self.client:
            # Azure Key Vault secret names only allow [0-9a-zA-Z-] (no underscores)
            # Try both hyphenated and lowercase variations
            candidates = [
                key.replace("_", "-"),
                key.replace("_", "-").lower(),
                key,
            ]
            for secret_name in candidates:
                try:
                    secret_obj = self.client.get_secret(secret_name)
                    if secret_obj and secret_obj.value is not None:
                        logger.debug(f"Loaded '{key}' from Azure Key Vault (as '{secret_name}').")
                        return secret_obj.value
                except Exception:
                    # Secret not found in Key Vault or access denied; continue to fallback
                    pass

        # 2. Fall back to local environment (.env / os.environ)
        val = os.getenv(key)
        if val is not None and val != "":
            logger.debug(f"Loaded '{key}' from local environment / .env.")
            return val

        # 3. Default
        return default


# Global singleton instance
secrets = SecretManager()
