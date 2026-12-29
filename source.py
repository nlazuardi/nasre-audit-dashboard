from io import BytesIO
from pathlib import Path
from urllib.parse import parse_qsl, quote, unquote, urlencode, urlsplit, urlunsplit
from zipfile import is_zipfile

import msoffcrypto
import msal
import requests

from audit_data import DataError

MAX_BYTES = 25 * 1024 * 1024
TIMEOUT = (8, 30)
GRAPH = 'https://graph.microsoft.com/v1.0'
APP_DIR = Path(__file__).resolve().parent


def download(session, url, headers=None):
    with session.get(url, headers=headers, timeout=TIMEOUT, stream=True) as res:
        if res.status_code in (401, 403):
            raise DataError(f'Akses sumber ditolak ({res.status_code}). Periksa izin unduh atau akses Microsoft Graph.')
        if not res.ok:
            raise DataError(f'Server sumber mengembalikan HTTP {res.status_code}. Periksa URL dan akses file.')
        out = BytesIO()
        for chunk in res.iter_content(65536):
            out.write(chunk)
            if out.tell() > MAX_BYTES:
                raise DataError('Workbook melebihi batas unduhan 25 MB.')
        return out.getvalue()


def graph_resource(cfg, parsed):
    if cfg.get('drive_id') and cfg.get('item_id'):
        return f"/drives/{quote(cfg['drive_id'], safe='')}/items/{quote(cfg['item_id'], safe='')}"
    path = unquote(parsed.path)
    if path.startswith('/:x:/r/'):
        path = path[len('/:x:/r'):]
    file_name = path.rsplit('/', 1)[-1]
    # Canonical URLs can point to any document library. Resolve its drive by its webUrl.
    parts = path.strip('/').split('/')
    if len(parts) < 4 or parts[0].casefold() not in ('sites', 'teams', 'personal') or not file_name.lower().endswith('.xlsx'):
        raise DataError('Graph memerlukan URL file kanonis /sites/.../*.xlsx atau drive_id dan item_id untuk link berbagi.')
    return '/' + '/'.join(parts[:2]), '/' + '/'.join(parts[2:])


def graph_download(session, cfg, parsed):
    needed = ['tenant_id', 'client_id', 'client_secret']
    if not all(cfg.get(key) for key in needed):
        raise DataError('Isi tenant_id, client_id, dan client_secret untuk mode Graph.')
    graph_app = msal.ConfidentialClientApplication(
        cfg['client_id'], authority=f"https://login.microsoftonline.com/{cfg['tenant_id']}",
        client_credential=cfg['client_secret'], timeout=TIMEOUT,
    )
    token = graph_app.acquire_token_for_client(scopes=['https://graph.microsoft.com/.default']).get('access_token')
    if not token:
        raise DataError('Microsoft Entra tidak memberikan token. Periksa kredensial dan persetujuan admin.')
    headers = {'Authorization': f'Bearer {token}'}
    resource = graph_resource(cfg, parsed)
    if isinstance(resource, tuple):
        site_path, file_path = resource
        if cfg.get('site_id'):
            site_id = cfg['site_id']
        else:
            site = session.get(f'{GRAPH}/sites/{parsed.hostname}:{quote(site_path, safe="/")}', headers=headers, timeout=TIMEOUT)
            if not site.ok:
                raise DataError(f'Site SharePoint tidak dapat diakses ({site.status_code}). Periksa izin atau isi site_id.')
            site_id = site.json()['id']
        page_url = f'{GRAPH}/sites/{quote(site_id, safe=",")}/drives?$select=id,webUrl'
        target_path = (site_path + file_path).casefold()
        while page_url and page_url.startswith(f'{GRAPH}/'):
            page = session.get(page_url, headers=headers, timeout=TIMEOUT)
            if not page.ok:
                raise DataError(f'Library SharePoint tidak dapat diakses ({page.status_code}). Periksa izin baca.')
            results = page.json()
            for drive in results.get('value', []):
                prefix = unquote(urlsplit(drive.get('webUrl', '')).path).rstrip('/')
                if prefix and target_path.startswith(prefix.casefold() + '/'):
                    relative = (site_path + file_path)[len(prefix) + 1:]
                    resource = f"/drives/{quote(drive['id'], safe='')}/root:/{quote(relative, safe='/')}:"
                    break
            if isinstance(resource, str):
                break
            page_url = results.get('@odata.nextLink')
        if not isinstance(resource, str):
            raise DataError('Library tidak cocok dengan URL file. Gunakan drive_id dan item_id.')
    return download(session, f'{GRAPH}{resource}/content', headers=headers)


def get_workbook(cfg):
    mode = cfg.get('mode', 'local')
    if mode == 'local':
        path = APP_DIR / cfg.get('path', '../Monitoring Permintaan Data (1).xlsx')
        if not path.is_file():
            raise DataError('File lokal belum ditemukan. Isi [excel].path atau konfigurasi sumber SharePoint.')
        if path.stat().st_size > MAX_BYTES:
            raise DataError('Workbook melebihi batas 25 MB.')
        payload = path.read_bytes()
    else:
        parsed = urlsplit(str(cfg.get('url', '')).strip())
        if not (parsed.scheme == 'https' and parsed.hostname and not parsed.username and not parsed.password):
            if mode != 'graph' or not (cfg.get('drive_id') and cfg.get('item_id')):
                raise DataError('Isi [excel].url dengan URL HTTPS yang valid.')
        with requests.Session() as session:
            if mode == 'graph':
                payload = graph_download(session, cfg, parsed)
            elif mode == 'direct':
                query = dict(parse_qsl(parsed.query, keep_blank_values=True))
                if parsed.hostname.casefold().endswith('.sharepoint.com'):
                    query['download'] = '1'
                payload = download(session, urlunsplit(parsed._replace(query=urlencode(query), fragment='')))
            else:
                raise DataError('Mode sumber harus local, direct, atau graph.')
    if not is_zipfile(BytesIO(payload)):
        if not payload.startswith(bytes.fromhex('D0CF11E0A1B11AE1')):
            raise DataError('Sumber tidak mengirim file Excel. Jika link membuka login, gunakan mode Graph.')
        password = cfg.get('password', '')
        if not password:
            raise DataError('File mungkin terenkripsi. Isi [excel].password jika file XLSX memiliki password buka.')
        try:
            encrypted = msoffcrypto.OfficeFile(BytesIO(payload))
            encrypted.load_key(password=password)
            out = BytesIO()
            encrypted.decrypt(out)
            payload = out.getvalue()
        except Exception as exc:
            raise DataError('File gagal dibuka dengan password yang dikonfigurasi. Periksa password dan format XLSX.') from exc
        if not is_zipfile(BytesIO(payload)):
            raise DataError('Format file setelah dibuka bukan XLSX.')
    return payload
