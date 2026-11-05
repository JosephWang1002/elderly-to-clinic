# -*- coding: utf-8 -*-
"""
B1 (Distance-priority) 列填充 - 基于高德API的真实距离
1. 地理编码居住地 → 坐标
2. 周边POI搜索医院 → 按驾车距离排序取TOP3
3. 驾车路径规划 → 路线简介 + 距离/时间
"""

import openpyxl
import requests
import configparser
import time
from urllib.parse import urlencode

# 加载配置
config = configparser.ConfigParser()
config.read(r'e:\BaiduNetdiskDownload\Code\tools\config.ini')
AMAP_KEY = config.get('AMAP', 'api_key')
CITY = '苏州'

print(f"AMAP_KEY: {AMAP_KEY[:6]}...{AMAP_KEY[-4:]}")

# ============================
# 高德API封装
# ============================

def geocode(address, city=CITY):
    """地址转经纬度"""
    params = {'address': address, 'city': city, 'key': AMAP_KEY, 'output': 'JSON'}
    url = f"https://restapi.amap.com/v3/geocode/geo?{urlencode(params)}"
    try:
        resp = requests.get(url, timeout=10)
        data = resp.json()
        if data.get('status') == '1' and data.get('geocodes'):
            loc = data['geocodes'][0]['location'].split(',')
            return {
                'lng': float(loc[0]), 'lat': float(loc[1]),
                'name': data['geocodes'][0].get('formatted_address', address),
                'location': data['geocodes'][0]['location']
            }
    except Exception as e:
        print(f"  地理编码失败: {e}")
    return None


def search_nearby_hospitals(location_str, radius=10000):
    """搜索周边医院 (POI类型090100 = 医疗保健服务)"""
    params = {
        'keywords': '医院',
        'types': '090100',
        'location': location_str,
        'radius': radius,
        'key': AMAP_KEY,
        'offset': 25,
        'page': 1,
        'extensions': 'all'
    }
    url = f"https://restapi.amap.com/v3/place/around?{urlencode(params)}"
    try:
        resp = requests.get(url, timeout=10)
        data = resp.json()
        if data.get('status') == '1':
            return data.get('pois', [])
        else:
            print(f"  POI搜索返回错误: {data}")
    except Exception as e:
        print(f"  POI搜索失败: {e}")
    return []


def get_driving_route(origin_lnglat, dest_lnglat):
    """获取驾车路线 - extensions=all 获取详细步骤"""
    params = {
        'origin': origin_lnglat,
        'destination': dest_lnglat,
        'key': AMAP_KEY,
        'strategy': '0',       # 速度优先
        'extensions': 'all'
    }
    url = f"https://restapi.amap.com/v3/direction/driving?{urlencode(params)}"
    try:
        resp = requests.get(url, timeout=10)
        data = resp.json()
        if data.get('status') == '1' and data.get('route', {}).get('paths'):
            path = data['route']['paths'][0]
            steps = path.get('steps', [])
            # 提取关键路段名
            road_names = []
            for s in steps:
                road = s.get('road', '')
                if road and road not in road_names and road != '无名路':
                    road_names.append(road)
            return {
                'distance': int(path.get('distance', 0)),
                'duration': int(path.get('duration', 0)),
                'steps': steps,
                'road_summary': ' → '.join(road_names[:8])  # 最多8条路
            }
    except Exception as e:
        print(f"  路径规划失败: {e}")
    return None


def haversine(lng1, lat1, lng2, lat2):
    """计算两点直线距离(km)"""
    import math
    R = 6371
    dlat = math.radians(lat2 - lat1)
    dlng = math.radians(lng2 - lng1)
    a = math.sin(dlat/2)**2 + math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) * math.sin(dlng/2)**2
    return R * 2 * math.atan2(math.sqrt(a), math.sqrt(1-a))


# ============================
# 主流程
# ============================

# 读取Excel
wb = openpyxl.load_workbook(r'e:\BaiduNetdiskDownload\suzhou_elderly_medical_scenarios.xlsx')
ws = wb.active

# 收集所有唯一居住地
residences = {}
for row in range(2, ws.max_row + 1):
    addr = ws.cell(row=row, column=4).value  # 居住地
    if addr and addr not in residences:
        residences[addr] = []

print(f"共 {len(residences)} 个唯一居住地")

# 第一步：地理编码所有居住地
print("\n=== 第一步：地理编码 ===")
geo_cache = {}
for i, addr in enumerate(residences.keys(), 1):
    full_addr = f"苏州市{addr}" if not addr.startswith('苏州') else addr
    print(f"  [{i}/{len(residences)}] {full_addr} ... ", end='', flush=True)
    result = geocode(full_addr)
    if result:
        geo_cache[addr] = result
        print(f"✓ ({result['lng']:.4f}, {result['lat']:.4f})")
    else:
        print(f"✗ 失败")
    time.sleep(0.3)

# 第二步：搜索周边医院
print("\n=== 第二步：搜索周边医院 ===")
hospital_cache = {}
for i, (addr, geo) in enumerate(geo_cache.items(), 1):
    print(f"  [{i}/{len(geo_cache)}] {addr} 周边医院 ... ", end='', flush=True)
    hospitals = search_nearby_hospitals(geo['location'])
    # 过滤：必须有名称，排除社区卫生服务站/诊所（类型偏社区）
    valid = [h for h in hospitals if h.get('name') and '医院' in h.get('name', '')]
    # 按直线距离排序
    for h in valid:
        loc = h.get('location', '0,0')
        if ',' not in loc:
            continue
        hlng, hlat = loc.split(',')
        h['_straight_dist'] = haversine(geo['lng'], geo['lat'], float(hlng), float(hlat))
    valid.sort(key=lambda h: h.get('_straight_dist', 999))
    hospital_cache[addr] = valid
    print(f"✓ 找到 {len(valid)} 家医院")
    time.sleep(0.3)

# 第三步：对每家医院的TOP3计算驾车路线
print("\n=== 第三步：规划驾车路线（TOP3）===")
route_cache = {}
for addr, geo in geo_cache.items():
    route_cache[addr] = []
    hospitals = hospital_cache.get(addr, [])[:3]
    for j, h in enumerate(hospitals):
        dest_loc = h.get('location', '')
        if not dest_loc:
            continue
        hname = h.get('name', '')
        print(f"  {addr[:10]} → {hname[:20]} ... ", end='', flush=True)
        route = get_driving_route(geo['location'], dest_loc)
        if route:
            route_cache[addr].append({
                'name': hname,
                'distance': route['distance'],
                'duration': route['duration'],
                'road_summary': route['road_summary']
            })
            print(f"✓ {route['distance']}m {route['duration']//60}分钟")
        else:
            # 降级：只用直线距离
            route_cache[addr].append({
                'name': hname,
                'distance': int(h.get('_straight_dist', 0) * 1000),
                'duration': int(h.get('_straight_dist', 0) / 30 * 3600),
                'road_summary': '（路径规划失败，以上为直线距离）'
            })
            print(f"✗ 降级为直线距离")
        time.sleep(0.5)

# 第四步：写入Excel B1列
print("\n=== 第四步：写入Excel ===")

for row in range(2, ws.max_row + 1):
    addr = ws.cell(row=row, column=4).value
    routes = route_cache.get(addr, [])
    
    if len(routes) >= 3:
        r0, r1, r2 = routes[0], routes[1], routes[2]
        
        # B1 TOP3
        top3 = f"1.{r0['name']}\n2.{r1['name']}\n3.{r2['name']}"
        
        # B1 route - 驾车路线简介
        route_text = (
            f"至【{r0['name']}】：经{r0['road_summary']}，约{r0['distance']}m / {r0['duration']//60}分钟;\n"
            f"至【{r1['name']}】：经{r1['road_summary']}，约{r1['distance']}m / {r1['duration']//60}分钟;\n"
            f"至【{r2['name']}】：经{r2['road_summary']}，约{r2['distance']}m / {r2['duration']//60}分钟"
        )
        
        # B1 rationale - 纯距离优先理由
        rationale = (
            f"基于高德API驾车距离排序：【{r0['name']}】最近（{r0['distance']}m/{r0['duration']//60}分钟），"
            f"【{r1['name']}】次之（{r1['distance']}m/{r1['duration']//60}分钟），"
            f"【{r2['name']}】第三（{r2['distance']}m/{r2['duration']//60}分钟）"
        )
        
        # B1 score - 基于最短距离的归一化分数（最近100分，距离翻倍则50分）
        min_dist = r0['distance']
        score = (
            f"1.{min(100, int(100 * min_dist / max(r0['distance'], 1)))}分 "
            f"2.{min(100, int(100 * min_dist / max(r1['distance'], 1)))}分 "
            f"3.{min(100, int(100 * min_dist / max(r2['distance'], 1)))}分"
        )
        
        ws.cell(row=row, column=15, value=top3)       # O: B1 TOP3
        ws.cell(row=row, column=16, value=route_text)  # P: B1 route
        ws.cell(row=row, column=17, value=rationale)   # Q: B1 rationale
        ws.cell(row=row, column=18, value=score)       # R: B1 score
        print(f"  Row {row} ✓")
    else:
        print(f"  Row {row} ✗ 医院数量不足: {len(routes)}")

# 保存
wb.save(r'e:\BaiduNetdiskDownload\suzhou_elderly_medical_scenarios.xlsx')
print(f"\n完成！共处理 {ws.max_row - 1} 个场景")
