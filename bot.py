import os
import time
from dataclasses import dataclass
from urllib.parse import urlparse
from typing import Any, Dict

import requests
import msal

from tulipService import Bot
from tulipService.model.variableModel import VariableModel
from dmsService import Dms


# ----------------------- Inputs -----------------------
@dataclass
class BotInputSchema:
    # SharePoint path-style config (all REQUIRED)
    siteIdBaseUrl: VariableModel = None           # e.g., https://graph.microsoft.com/v1.0/sites/<host>:/sites/
    siteName: VariableModel = None                # e.g., GLOBALBacardiAutomationServices
    downloadBaseUrl: VariableModel = None         # e.g., https://graph.microsoft.com/v1.0/sites/
    directory: VariableModel = None               # e.g., /drive/root:/General/Development/PEX/
    fileName: VariableModel = None                # e.g., RequesterMapping.xlsx

    # Retry knobs (REQUIRED)
    numberOfRetries: VariableModel = None         # e.g., 3
    retryIntervalInSeconds: VariableModel = None  # e.g., 30

    # OAuth2 identity for Graph (Client Credentials) (REQUIRED)
    Sharepoint_cred: VariableModel = None         # identity name containing oAuth2.clientId/clientSecret/scope

    # Token base (kept for authority construction)
    accessTokenBaseurl: VariableModel = None      # e.g., https://login.microsoftonline.com/
    accessTokenUrlExtension: VariableModel = None # unused with MSAL, kept for schema compatibility

    # DMS upload (REQUIRED)
    DMS_identity: VariableModel = None            # identity name with basicAuth for DMS
    tulipHostName: VariableModel = None           # e.g., https://dev-tulip.onebacardi.com

    # Tenant is NOT secret; can be in input.json
    ms_tenant_id: VariableModel = None

    # Present only to satisfy external validators; completely ignored by the code
    ms_client_id: VariableModel = None
    ms_client_secret: VariableModel = None


@dataclass
class BotOutputSchema:
    def __init__(self):
        ...


class BotLogic(Bot):
    def __init__(self) -> None:
        super().__init__()
        try:
            self.outputs = BotOutputSchema()
            self.input = self.bot_input.get_proposedBotInputs(BotInputs=BotInputSchema)

            # ---- alias shim (supports alternate names if configs evolve)
            def _alias(dst: str, *srcs: str):
                if getattr(self.input, dst, None) is None:
                    for s in srcs:
                        node = getattr(self.input, s, None)
                        if node is not None:
                            setattr(self.input, dst, node)
                            break

            _alias("Sharepoint_cred", "PEXSharepointIdentityKey", "SharepointCred", "SharePointCred", "SharepointIdentityKey")
            _alias("DMS_identity", "genericIdentityKey", "tulipGenericIdentityKey", "DmsIdentityKey")
            _alias("tulipHostName", "beekeeper_url", "BeekeeperUrl", "BeeKeeperUrl")
            _alias("siteIdBaseUrl", "SiteIdBaseUrl")
            _alias("downloadBaseUrl", "DownloadBaseUrl")
            _alias("numberOfRetries", "NumberOfRetries")
            _alias("retryIntervalInSeconds", "RetryIntervalInSeconds")

            # safe getter
            def _val(node: VariableModel, default: Any = "") -> Any:
                if node is None:
                    return default
                v = getattr(node, "value", default)
                return v

            # ---------------- Required SP pieces ----------------
            self._site_id_base = str(_val(self.input.siteIdBaseUrl)).strip()
            self._site_name = str(_val(self.input.siteName)).strip()
            self._dl_base = str(_val(self.input.downloadBaseUrl)).strip()
            self._directory = str(_val(self.input.directory)).strip()
            self._file_name = str(_val(self.input.fileName)).strip()

            if not all([self._site_id_base, self._site_name, self._dl_base, self._directory, self._file_name]):
                raise ValueError("siteIdBaseUrl, siteName, downloadBaseUrl, directory, and fileName are all required.")

            # Retries
            try:
                self._retries = int(_val(self.input.numberOfRetries, 3))
            except Exception:
                self._retries = 3
            try:
                self._retry_delay = int(_val(self.input.retryIntervalInSeconds, 30))
            except Exception:
                self._retry_delay = 30

            # ---------------- Graph (OAuth2) via identity ONLY ----------------
            sp_ident_key = str(_val(self.input.Sharepoint_cred)).strip()
            if not sp_ident_key:
                raise ValueError("Sharepoint_cred (identity name for Graph OAuth2) is required.")
            sp_ident = self.bot_input.get_identity(sp_ident_key)
            oidc = getattr(sp_ident.credential, "oAuth2", None)

            # STRICT: read creds from IDENTITY ONLY
            self._client_id = getattr(oidc, "clientId", None)
            self._client_secret = getattr(oidc, "clientSecret", None)
            if not (self._client_id and self._client_secret):
                raise ValueError(
                    f"Identity '{sp_ident_key}' must contain oAuth2.clientId and oAuth2.clientSecret."
                )

            # scope default
            self._scope = getattr(oidc, "scope", None) or "https://graph.microsoft.com/.default"

            # tenant / authority: use accessTokenBaseurl + tenant; tenant defaults to 'organizations'
            base_auth = (str(_val(self.input.accessTokenBaseurl)).strip() or "https://login.microsoftonline.com/").rstrip("/")
            tenant = (str(_val(self.input.ms_tenant_id)).strip() or "organizations").strip("/")
            self._authority = f"{base_auth}/{tenant}"

            # ---------------- DMS client ----------------
            dms_ident_key = str(_val(self.input.DMS_identity)).strip()
            if not dms_ident_key:
                raise ValueError("DMS_identity (basicAuth identity name for DMS) is required.")
            dms_ident = self.bot_input.get_identity(dms_ident_key)

            tulip_host = str(_val(self.input.tulipHostName)).strip()
            if not tulip_host:
                raise ValueError("tulipHostName is required (e.g., https://dev-tulip.onebacardi.com)")
            parsed = urlparse(tulip_host)
            if not (parsed.scheme and parsed.netloc):
                raise ValueError(f"Invalid tulipHostName: {tulip_host}")
            beekeeper_base = f"{parsed.scheme}://{parsed.netloc}"

            self._dms = Dms(
                beekeeper_url=beekeeper_base,
                user_name=dms_ident.credential.basicAuth.username,
                password=dms_ident.credential.basicAuth.password,
                logger=self.log,
            )
            self.log.info(f"DMS client initialized for upload at {beekeeper_base}.")

        except Exception as error:
            self.log.error(f"Error in initiating bot: {error}")

    # ------------------------------ MAIN ------------------------------
    def main(self):
        try:
            workdir = getattr(self, "working_dir", os.getcwd())
            os.makedirs(workdir, exist_ok=True)

            # 1) Download from SharePoint with retry (site -> link -> stream)
            local_path = self._download_with_retry(save_directory=workdir)
            self.log.info(f"Downloaded to: {local_path}")

            # 2) Upload to DMS
            file_sig = self.upload_to_dms(local_path)
            self.bot_output.add_variable("dms_signature",file_sig)
            self.bot_output.success(f"DMS file signature: {file_sig}")

        except Exception as error:
            self.log.error(f"Error in main execution: {error}")
            self.bot_output.error()

    # -------------------------- SharePoint / Graph --------------------------
    def _get_graph_token(self) -> str:
        app = msal.ConfidentialClientApplication(
            client_id=self._client_id,
            client_credential=self._client_secret,
            authority=self._authority,
        )
        scopes = [self._scope]
        result = app.acquire_token_silent(scopes=scopes, account=None) or app.acquire_token_for_client(scopes=scopes)
        if not result or "access_token" not in result:
            raise RuntimeError(f"Graph token acquisition failed: {result.get('error_description') if result else 'unknown error'}")
        return result["access_token"]

    def _resolve_site_id(self, headers: Dict[str, str]) -> str:
        url = f"{self._site_id_base}{self._site_name}"
        r = requests.get(url, headers=headers, timeout=60)
        r.raise_for_status()
        data = r.json()
        site_id = data.get("id")
        if not site_id:
            raise RuntimeError(f"Site id not found in response for {url}: {data}")
        return site_id

    def _get_download_link(self, site_id: str, headers: Dict[str, str]) -> str:
        url = f"{self._dl_base}{site_id}{self._directory}{self._file_name}"
        r = requests.get(url, headers=headers, timeout=120)
        r.raise_for_status()
        data = r.json()
        dl = data.get("@microsoft.graph.downloadUrl")
        if not dl:
            raise RuntimeError(f"@microsoft.graph.downloadUrl missing in response for {url}: {data}")
        return dl

    def _stream_download(self, download_url: str, headers: Dict[str, str], save_directory: str) -> str:
        out_path = os.path.join(save_directory, self._file_name or "downloaded_file")
        with requests.get(download_url, headers=headers, stream=True, timeout=600) as resp:
            resp.raise_for_status()
            with open(out_path, "wb") as f:
                for chunk in resp.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
        return out_path

    def _download_with_retry(self, save_directory: str) -> str:
        last_err = None
        retries = max(1, self._retries)
        for attempt in range(1, retries + 1):
            try:
                self.log.info(f"[SP DL] Attempt {attempt}/{retries}")
                token = self._get_graph_token()
                headers = {"Authorization": f"Bearer {token}"}
                site_id = self._resolve_site_id(headers)
                self.log.info(f"[SP DL] Site id: {site_id}")
                dl_link = self._get_download_link(site_id, headers)
                self.log.info(f"[SP DL] Download link acquired.")
                local_path = self._stream_download(dl_link, headers, save_directory)
                self.log.info(f"[SP DL] Download complete.")
                return local_path
            except Exception as e:
                last_err = e
                self.log.error(f"[SP DL] Attempt {attempt} failed: {e}")
                if attempt < retries:
                    time.sleep(max(1, self._retry_delay))
        raise RuntimeError(f"Failed to download from SharePoint after {retries} attempts: {last_err}")

    # -------------------------- DMS Upload --------------------------
    def upload_to_dms(self, filename: str) -> str:
        try:
            if not os.path.isfile(filename):
                raise FileNotFoundError(f"File not found for DMS upload: {filename}")
            time.sleep(1)  # small delay to ensure FS flush
            self.log.info(f"Uploading to DMS: {filename}")
            file_sig = self._dms.upload_file_to_dms(filename)
            self.log.info(f"DMS upload successful. Signature: {file_sig}")
            return file_sig
        except Exception as error:
            self.log.error(f"Error while uploading to DMS: {error}")
            raise
