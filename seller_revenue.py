"""Doanh thu seller theo tháng — đọc sheet AppSheet "Theo dõi Koi" (tab Ori), giống view V_DT_Seller:
SUM(Doanh thu) theo 'Tên seller', lọc 'Ngày bắt đầu' trong tháng. Cần service account ~/.gsc-credentials/koileather.json."""
import re, os, warnings
warnings.filterwarnings('ignore')
SID = '1dZ-Y_VRHmPpJU0ng8nMZy5sgR362h6OUxrWWzB-t_3w'
CRED = os.path.expanduser('~/.gsc-credentials/koileather.json')


def _num(x):
    if isinstance(x, (int, float)): return float(x)
    s = re.sub(r'[^\d\-]', '', str(x))
    return float(s) if s else 0.0


def seller_orders(month, year):
    """[(STT, Ngày bắt đầu, Tên seller, Doanh thu, Tên sản phẩm)] của tháng."""
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    cr = service_account.Credentials.from_service_account_file(CRED, scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    S = build('sheets', 'v4', credentials=cr, cache_discovery=False).spreadsheets()
    v = S.values().get(spreadsheetId=SID, range='Ori!A1:U', valueRenderOption='UNFORMATTED_VALUE',
                       dateTimeRenderOption='FORMATTED_STRING').execute()['values']
    H = [h.strip() for h in v[0]]; ix = {h: i for i, h in enumerate(H)}
    g = lambda r, k: r[ix[k]] if len(r) > ix[k] else ''
    out = []
    for r in v[1:]:
        m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})', str(g(r, 'Ngày bắt đầu')))
        if not m or (int(m.group(2)), int(m.group(3))) != (month, year): continue
        out.append((g(r, 'STT'), m.group(0), str(g(r, 'Tên seller')).strip(), _num(g(r, 'Doanh thu')), str(g(r, 'Tên sản phẩm'))))
    return out


def seller_revenue(month, year):
    tot = {}
    for _, _, s, d, _ in seller_orders(month, year):
        tot[s] = tot.get(s, 0) + d
    return tot
