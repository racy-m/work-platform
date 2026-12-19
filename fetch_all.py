# -*- coding: utf-8 -*-
"""拉取平台综合查询全量（电子票/非电子票）+ 导出对照，保存原始真实数据。"""
import json, subprocess, os, datetime

TOK = subprocess.check_output(['bash', '-lc', 'cat /tmp/tok.txt'], text=True).strip()
BASE = 'http://10.112.207.125:8001'
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATE = '2026-12-19'


def api(path, payload):
    r = subprocess.run(['curl', '-s', '--max-time', '120', '-X', 'POST', BASE + path,
                        '-H', 'Authorization: Bearer ' + TOK,
                        '-H', 'Content-Type: application/json-patch+json',
                        '-H', 'Accept: application/json', '-d', json.dumps(payload)],
                       capture_output=True, text=True)
    return json.loads(r.stdout)


def export(name, payload):
    out = os.path.join(BASE_DIR, name)
    r = subprocess.run(['curl', '-s', '--max-time', '180', '-X', 'POST', BASE + '/api/JobTicket/BasePageExport',
                        '-H', 'Authorization: Bearer ' + TOK, '-H', 'Content-Type: application/json',
                        '-H', 'Accept: */*', '-d', json.dumps(payload), '-o', out,
                        '-w', '%{http_code} %{size_download}'], capture_output=True, text=True)
    print('export', name, r.stdout.strip())
    return out


def collect(elec, size=100):
    payload = {'orgId': 1300000000101, 'jobStartDate': DATE, 'jobEndDate': DATE,
               'isElectronicTicket': elec, 'page': 1, 'pageSize': size, 'total': 0}
    d = api('/api/jobTicket/basePage', payload)
    r = d['result']
    items = r['items']
    pages = 1
    while len(items) < r['total'] and pages < 50:
        pages += 1
        payload['page'] = pages
        d2 = api('/api/jobTicket/basePage', payload)
        items.extend(d2['result']['items'])
    return {'query_time': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'date': DATE, 'isElectronicTicket': elec, 'pageSize': size,
            'total': r['total'], 'totalPages': r['totalPages'], 'items': items,
            'raw': d}


def main():
    elec = collect(True)
    paper = collect(False)
    print('电子票 total', elec['total'], 'items', len(elec['items']))
    print('非电子票 total', paper['total'], 'items', len(paper['items']))
    data = {'date': DATE, 'fetched_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'electronic': elec, 'paper': paper}
    out = os.path.join(BASE_DIR, '查询全量_20261219.json')
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print('saved', out)
    export('平台导出_电子票_20261219.xlsx',
           {'orgId': 1300000000101, 'jobStartDate': DATE, 'jobEndDate': DATE, 'isElectronicTicket': True,
            'page': 1, 'pageSize': 100, 'total': 0})
    export('平台导出_非电子票_20261219.xlsx',
           {'orgId': 1300000000101, 'jobStartDate': DATE, 'jobEndDate': DATE, 'isElectronicTicket': False,
            'page': 1, 'pageSize': 100, 'total': 0})
    # 明细核查
    print('\n=== 电子票建设公司 ===')
    for it in elec['items']:
        if it.get('constructionUnitName') == '建设公司':
            print(' ', it['appointNum'], '|', it['localDeptName'], '| status', it.get('ticketStatus'),
                  '|', it['jobName'][:56])
    print('=== 非电子票建设公司 ===')
    for it in paper['items']:
        if it.get('constructionUnitName') == '建设公司':
            print(' ', it['appointNum'], '|', it['localDeptName'], '| status', it.get('ticketStatus'),
                  '|', it['jobName'][:56])


if __name__ == '__main__':
    main()
