# -*- coding: utf-8 -*-
from flask import Flask, render_template, request, jsonify, send_file, make_response
import pymssql
import traceback
import os
import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from io import BytesIO
import tempfile
from urllib.parse import quote

app = Flask(__name__)
app.config['JSON_AS_ASCII'] = False  # 解决中文乱码
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size

# 设置响应编码
@app.after_request
def after_request(response):
    if 'application/json' in response.headers.get('Content-Type', ''):
        response.headers['Content-Type'] = 'application/json; charset=utf-8'
    elif 'text/html' in response.headers.get('Content-Type', ''):
        response.headers['Content-Type'] = 'text/html; charset=utf-8'
    return response

# ==================== 数据库配置 ====================
DB_CONFIG = {
    'server': '',
    'user': '',
    'password': '',
    'database': '',
    'port': 
    'charset': 'GBK'  # SQL Server 中文通常用 GBK 编码
}
# ==================================================

def log_sql(sql, params=None):
    """记录SQL语句到日志文件"""
    log_dir = os.path.join(os.path.dirname(__file__), 'sql_logs')
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)
    log_file = os.path.join(log_dir, datetime.datetime.now().strftime('%Y-%m-%d') + '.txt')
    with open(log_file, 'a', encoding='utf-8') as f:
        timestamp = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        f.write(f'[{timestamp}] SQL: {sql}\n')
        if params:
            f.write(f'[{timestamp}] PARAMS: {params}\n')
        f.write('\n')

def get_db_connection():
    """获取数据库连接"""
    try:
        conn = pymssql.connect(
            server=DB_CONFIG['server'],
            user=DB_CONFIG['user'],
            password=DB_CONFIG['password'],
            database=DB_CONFIG['database'],
            port=DB_CONFIG['port'],
            charset=DB_CONFIG['charset']  # 使用 GBK 编码
        )
        return conn
    except Exception as e:
        return None

@app.route('/')
def index():
    """主页"""
    return render_template('index.html')

@app.route('/get_khwl', methods=['POST'])
def get_khwl():
    """查询客户物料编码 - 获取物料ID和图号"""
    try:
        if not request.json:
            return jsonify({'error': '请发送JSON格式的请求体', 'detail': 'Content-Type: application/json'}), 400
        
        KHWL_KHWLID = request.json.get('KHWL_KHWLID', '').strip()
        print(f"接收到客户物料编码: {KHWL_KHWLID}")
        if not KHWL_KHWLID:
            return jsonify({
                'error': '参数验证失败', 
                'detail': '客户物料编码(KHWL_KHWLID)不能为空',
                'required_params': ['KHWL_KHWLID'],
                'example': {'KHWL_KHWLID': ''}
            }), 400
    except Exception as e:
        return jsonify({
            'error': '请求解析失败',
            'detail': f'JSON格式错误: {str(e)}',
            'expected_format': 'application/json'
        }), 400
    
    conn = get_db_connection()
    if not conn:
        return jsonify({'error': '数据库连接失败'}), 500
    
    try:
        cursor = conn.cursor()
        
        # 查询KHWL表 - 获取所有匹配的结果
        khwl_sql = "SELECT khwl_wlid, khwl_tz FROM KHWL WHERE KHWL_KHWLID = %s"
        log_sql(khwl_sql, (KHWL_KHWLID,))
        cursor.execute(khwl_sql, (KHWL_KHWLID,))
        results = cursor.fetchall()
        print(f"查询客户物料编码: {KHWL_KHWLID}, 结果条数: {len(results) if results else 0}")
        
        if not results:
            return jsonify({
                'error': '查询失败',
                'detail': f'未找到客户物料编码: {KHWL_KHWLID}',
                'query_code': KHWL_KHWLID
            }), 404
        
        # 处理所有查询结果，用逗号隔开
        khwl_wlid_list = []
        khwl_tz_list = []
        
        for result in results:
            khwl_wlid = result[0].strip() if isinstance(result[0], str) else result[0]
            khwl_tz = result[1].strip() if (result[1] and isinstance(result[1], str)) else (result[1] if result[1] else '')
            
            khwl_wlid_list.append(str(khwl_wlid))
            khwl_tz_list.append(str(khwl_tz))
        
        return jsonify({
            'success': True,
            'count': len(results),
            'khwl_wlid': ', '.join(khwl_wlid_list),  # 用逗号隔开
            'khwl_tz': ', '.join(khwl_tz_list)       # 用逗号隔开
        })
    except Exception as e:
        return jsonify({
            'error': '查询失败',
            'detail': str(e)
        }), 500
    finally:
        conn.close()

@app.route('/search', methods=['POST'])
def search():
    """搜索接口 - 根据wl_wlid查询树形物料结构及库存"""
    wl_wlid = request.json.get('wl_wlid', '').strip()
    demand_qty = request.json.get('demand_qty', None)  # 获取可选的需求数量
    khwl_tz = request.json.get('khwl_tz', '')  # 获取图号
    
    if not wl_wlid:
        return jsonify({'error': '请输入物料编号'}), 400
    
    # 验证需求数量
    if demand_qty is not None:
        try:
            demand_qty = float(demand_qty)
            if demand_qty < 0:
                return jsonify({'error': '需求数量不能为负数'}), 400
        except (ValueError, TypeError):
            return jsonify({'error': '需求数量必须是有效的数字'}), 400
    
    conn = get_db_connection()
    if not conn:
        return jsonify({'error': '数据库连接失败'}), 500
    
    try:
        cursor = conn.cursor()
        
        # 验证根节点物料是否存在
        verify_sql = "SELECT WL_WLID, WL_MC FROM wl WHERE WL_WLID = %s"
        log_sql(verify_sql, (wl_wlid,))
        cursor.execute(verify_sql, (wl_wlid,))
        root_result = cursor.fetchone()
        
        if not root_result:
            return jsonify({'error': f'未找到物料编号: {wl_wlid}'}), 404
        
        # 递归查询树形结构
        def get_bom_tree(bomid, level=0, visited=None):
            """递归获取BOM树形结构"""
            if visited is None:
                visited = set()
            
            # 防止循环引用
            if bomid in visited:
                return []
            visited.add(bomid)
            
            bom_sql = """
            SELECT b.WL_MC, a.BOM_WLID, a.BOM_SL
            FROM BOM a
            LEFT JOIN wl b ON a.BOM_WLID = b.WL_WLID
            WHERE a.BOM_BOMID = %s
            """
            log_sql(bom_sql, (bomid,))
            cursor.execute(bom_sql, (bomid,))
            results = cursor.fetchall()
            
            tree_data = []
            for row in results:
                wl_mc = row[0] if row[0] else ''
                bom_wlid = row[1]
                bom_sl = float(row[2]) if row[2] else 1.0
                
                node = {
                    'wl_wlid': bom_wlid,
                    'wl_mc': wl_mc,
                    'bom_sl': bom_sl,
                    'level': level,
                    'children': []
                }
                
                # 递归查询子节点
                children = get_bom_tree(bom_wlid, level + 1, visited)
                node['children'] = children
                
                tree_data.append(node)
            
            return tree_data
        
        # 构建树形结构（不包括根节点）
        tree = get_bom_tree(wl_wlid, 1)  # 子节点从level 1开始
        
        def flatten_tree(nodes, parent_path='', cumulative_ratio=1.0):
            """展平树形结构获取所有物料列表"""
            flat_list = []
            for i, node in enumerate(nodes):
                current_path = f"{parent_path}/{node['wl_wlid']}" if parent_path else node['wl_wlid']
                # 修复累积比例的计算：应该是父节点的累积比例 × 当前节点的bom_sl
                # 但注意：这里的 cumulative_ratio 参数已经是父节点的累积比例了
                current_cumulative_ratio = cumulative_ratio * node['bom_sl']
                item = {
                    'wl_wlid': node['wl_wlid'],
                    'wl_mc': node['wl_mc'],
                    'bom_sl': node['bom_sl'],
                    'cumulative_ratio': current_cumulative_ratio,
                    'level': node['level'],
                    'path': current_path
                }
                flat_list.append(item)
                if node['children']:
                    flat_list.extend(flatten_tree(node['children'], current_path, current_cumulative_ratio))
            return flat_list
        
        # 构建物料列表：先添加根节点（level=0），然后添加所有子节点（level>=1）
        # 根节点和所有子节点使用相同的查询逻辑获取库存数据
        root_node = {
            'wl_wlid': wl_wlid,
            'wl_mc': root_result[1],
            'bom_sl': 1.0,  # 根节点的单位用量
            'cumulative_ratio': 1.0,  # 根节点的累积比例也是1.0
            'level': 0,
            'path': wl_wlid
        }
        flat_materials = [root_node]
        
        # 添加所有子节点
        flat_materials.extend(flatten_tree(tree))
        
        if not flat_materials:
            return jsonify({
                'success': True,
                'data': [],
                'tree': tree,
                'root_wl_wlid': wl_wlid,
                'root_wl_mc': root_result[1],
                'total_count': 0
            })
        
        # 获取所有物料的ID，并进行strip处理去除空格
        wl_id_list = [item['wl_wlid'].strip() if isinstance(item['wl_wlid'], str) else item['wl_wlid'] for item in flat_materials]
        
        # 同时更新flat_materials中的wl_wlid，保持一致
        for item in flat_materials:
            if isinstance(item['wl_wlid'], str):
                item['wl_wlid'] = item['wl_wlid'].strip()
        
        # 查询期初数量
        try:
            placeholders = ','.join(['%s'] * len(wl_id_list))
            initial_qty_sql = f"""
            SELECT 
                KCSWZQC_WLID,
                SUM(ISNULL(KCSWZQC_JCSL, 0)) AS total_jcsl
            FROM KCSWZQC
            WHERE KCSWZQC_WLID IN ({placeholders})
            AND KCSWZQC_YEAR = '2019'
            AND KCSWZQC_CKID NOT IN (208)
            GROUP BY KCSWZQC_WLID
            """
            log_sql(initial_qty_sql, wl_id_list)
            cursor.execute(initial_qty_sql, wl_id_list)
            initial_qty_results = cursor.fetchall()
            
            initial_dict = {}
            for row in initial_qty_results:
                wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                initial_dict[wlid] = float(row[1]) if row[1] else 0
        except Exception as e:
            initial_dict = {}
        
        # 查询库存信息
        try:
            placeholders = ','.join(['%s'] * len(wl_id_list))
            stock_sql = f"""
            SELECT 
                KCSWZMX_WLID,
                SUM(ISNULL(KCSWZMX_RKSL, 0)) AS total_rksl,
                SUM(ISNULL(KCSWZMX_CKSL, 0)) AS total_cksl,
                SUM(ISNULL(KCSWZMX_RKSL, 0) - ISNULL(KCSWZMX_CKSL, 0)) AS remaining
            FROM KCSWZMX
            INNER JOIN CK ON KCSWZMX.KCSWZMX_CKID = CK.ck_ckid
            WHERE KCSWZMX_WLID IN ({placeholders})
            AND CK.ck_yxkc = 'Y'
            AND CK.ck_ckid != '208'
            GROUP BY KCSWZMX_WLID
            """
            log_sql(stock_sql, wl_id_list)
            cursor.execute(stock_sql, wl_id_list)
            stock_results = cursor.fetchall()
            
            stock_dict = {}
            for row in stock_results:
                wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                stock_dict[wlid] = {
                    'rksl': float(row[1]) if row[1] else 0,
                    'cksl': float(row[2]) if row[2] else 0,
                    'remaining': float(row[3]) if row[3] else 0
                }
        except Exception as e:
            import traceback
            stock_dict = {}
        
        # 查询进料检验数据
        try:
            placeholders = ','.join(['%s'] * len(wl_id_list))
            income_inspection_sql = f"""
            SELECT jydx_wlid, SUM(ISNULL(jydx_sjsl, 0)) AS total_qty
            FROM JYDX
            WHERE jydx_wlid IN ({placeholders})
            AND jydx_jylx = 10
            AND jydx_wpid NOT IN ('zzzz', 'zzzy')
            GROUP BY jydx_wlid
            """
            log_sql(income_inspection_sql, wl_id_list)
            cursor.execute(income_inspection_sql, wl_id_list)
            income_inspection_results = cursor.fetchall()
            
            income_inspection_dict = {}
            for row in income_inspection_results:
                wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                income_inspection_dict[wlid] = float(row[1]) if row[1] else 0
        except Exception as e:
            income_inspection_dict = {}
        
        # 查询完工检验数据
        try:
            placeholders = ','.join(['%s'] * len(wl_id_list))
            completion_inspection_sql = f"""
            SELECT jydx_wlid, SUM(ISNULL(jydx_sjsl, 0)) AS total_qty
            FROM JYDX
            WHERE jydx_wlid IN ({placeholders})
            AND jydx_jylx = 29
            AND jydx_wpid NOT IN ('zzzz', 'zzzy')
            GROUP BY jydx_wlid
            """
            log_sql(completion_inspection_sql, wl_id_list)
            cursor.execute(completion_inspection_sql, wl_id_list)
            completion_inspection_results = cursor.fetchall()
            
            completion_inspection_dict = {}
            for row in completion_inspection_results:
                wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                completion_inspection_dict[wlid] = float(row[1]) if row[1] else 0
        except Exception as e:
            completion_inspection_dict = {}
        
        # 合并所有信息
        for item in flat_materials:
            wlid = item['wl_wlid']
            initial_qty = initial_dict.get(wlid, 0)
            stock_info = stock_dict.get(wlid, {'rksl': 0, 'cksl': 0, 'remaining': 0})
            income_inspection = income_inspection_dict.get(wlid, 0)
            completion_inspection = completion_inspection_dict.get(wlid, 0)
            
            item['initial_qty'] = initial_qty
            item['rksl'] = stock_info['rksl']
            item['cksl'] = stock_info['cksl']
            item['remaining'] = stock_info['remaining']
            item['income_inspection'] = income_inspection
            item['completion_inspection'] = completion_inspection
            # 含检验剩余 = 进料检验 - 完工检验
            item['inspection_remaining'] = income_inspection - completion_inspection
            item['total_with_initial'] = stock_info['remaining'] + initial_qty
            # 最终可用 = 含期初剩余 + 含检验剩余
            item['total_available'] = item['total_with_initial'] + item['inspection_remaining']
        
        # 需求分析逻辑
        overall_satisfied = True
        if demand_qty is not None and demand_qty > 0:
            # 计算根节点是否满足需求
            root_total_available = flat_materials[0]['total_available']
            
            if demand_qty <= root_total_available:
                # 根节点满足需求
                flat_materials[0]['required_qty'] = demand_qty
                flat_materials[0]['shortage_qty'] = 0
                flat_materials[0]['satisfied'] = True
                # 子节点无需求
                for item in flat_materials[1:]:
                    item['required_qty'] = 0
                    item['shortage_qty'] = 0
                    item['satisfied'] = True
            else:
                # 根节点不满足
                flat_materials[0]['required_qty'] = demand_qty
                root_shortage = demand_qty - root_total_available
                flat_materials[0]['shortage_qty'] = root_shortage
                flat_materials[0]['satisfied'] = False
                overall_satisfied = False
                
                # 创建一个字典来跟踪每个物料的短缺数量，用于传递给其子节点
                shortage_dict = {}
                
                # 按层级顺序处理物料（从低level到高level）
                # 先按level排序，确保父节点先处理
                sorted_materials = sorted(flat_materials[1:], key=lambda x: x['level'])
                
                for item in sorted_materials:
                    # 获取父节点的短缺
                    parent_path = '/'.join(item['path'].split('/')[:-1])
                    parent_shortage = shortage_dict.get(parent_path, root_shortage)
                    
                    # 计算当前物料的需求量 = 单位用量 × 父节点短缺
                    # 注意：bom_sl 是相对于父节点的用量
                    required = item['bom_sl'] * parent_shortage
                    # print(f"子节点: {item['wl_wlid']}, bom_sl: {item['bom_sl']}, parent_shortage: {parent_shortage}")
                    # print(f"计算需求: {item['bom_sl']} × {parent_shortage} = {required}")
                    
                    item['required_qty'] = required
                    
                    # 实际可用（含检验剩余）
                    available = item['total_available']
                    
                    if available >= required:
                        # 满足需求
                        item['shortage_qty'] = 0
                        item['satisfied'] = True
                        # 该物料不缺，但其子节点可能需要
                        # 记录短缺为0，这样子节点就不会有需求
                        shortage_dict[item['path']] = 0
                    else:
                        # 不满足需求
                        shortage = required - available
                        item['shortage_qty'] = shortage
                        item['satisfied'] = False
                        overall_satisfied = False
                        # 记录当前物料的短缺，供其子节点使用
                        shortage_dict[item['path']] = shortage
                    
                    # print(f"结果: required={required}, available={available}, shortage={item.get('shortage_qty')}")
                    
        return jsonify({
            'success': True,
            'data': flat_materials,
            'tree': tree,
            'root_wl_wlid': wl_wlid,
            'root_wl_mc': root_result[1],
            'total_count': len(flat_materials),
            'demand_qty': demand_qty,
            'overall_satisfied': overall_satisfied if demand_qty is not None else None,
            'khwl_tz': khwl_tz
        })
        
    except Exception as e:
        return jsonify({'error': f'查询失败: {str(e)}'}), 500
    finally:
        conn.close()

@app.route('/upload_excel', methods=['POST'])
def upload_excel():
    """处理上传的Excel文件，计算并生成包含完整信息的新Excel"""
    try:
        # 接收上传的文件
        if 'file' not in request.files:
            return jsonify({'error': '未上传文件'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'error': '文件名为空'}), 400
        
        if not file.filename.endswith(('.xlsx', '.xls')):
            return jsonify({'error': '只支持Excel文件 (.xlsx, .xls)'}), 400
        
        # 读取上传的Excel
        try:
            uploaded_wb = load_workbook(file)
            ws = uploaded_wb.active
        except Exception as e:
            return jsonify({'error': f'Excel文件无法读取: {str(e)}'}), 400
        
        # 识别列位置：根据标题行查找"客户物料编码"和"需求数量"列
        header_row = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
        KHWL_KHWLID_col = None
        demand_qty_col = None
        
        for col_idx, header in enumerate(header_row):
            if header:
                header_str = str(header).strip().lower()
                if '客户物料编码' in header_str or '客户料' in header_str or '客户编码' in header_str:
                    KHWL_KHWLID_col = col_idx
                elif '需求' in header_str and '数量' in header_str:
                    demand_qty_col = col_idx
                elif '需求量' in header_str or '需求数' in header_str:
                    demand_qty_col = col_idx
        
        # 如果没有找到必要列，返回错误
        if KHWL_KHWLID_col is None:
            return jsonify({'error': '找不到"客户物料编码"列，请确保Excel包含此列'}), 400
        if demand_qty_col is None:
            return jsonify({'error': '找不到"需求数量"列，请确保Excel包含此列'}), 400
        
        # 解析输入数据：客户物料编码、需求数量
        records = []
        for row in ws.iter_rows(min_row=2, values_only=True):  # 跳过标题行
            if row[KHWL_KHWLID_col] and row[demand_qty_col] is not None:
                try:
                    records.append({
                        'KHWL_KHWLID': str(row[KHWL_KHWLID_col]).strip(),
                        'demand_qty': float(row[demand_qty_col])
                    })
                except (ValueError, TypeError):
                    continue
        
        if not records:
            return jsonify({'error': '没有有效的数据行'}), 400
        
        # 创建输出Excel
        output_wb = Workbook()
        output_ws = output_wb.active
        output_ws.title = '物料分析结果'
        
        # 设置表头
        headers = ['客户物料编码', '图号', '物料编码', '物料名称', '单位用量', 
                   '期初数量', '入库', '出库', '剩余', '进料检验', '完工检验', 
                   '含检验剩余', '含期初剩余', '需求量', '可用/短缺', '状态','当日缺料数量','最迟到货日期']
        output_ws.append(headers)
        
        # 设置表头样式
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF')
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for cell in output_ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        # 定义浅绿色填充（用于区分同一物料编码的多条记录）
        light_green_colors = [
            PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),  # 浅绿色1
            PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')   # 浅绿色2
        ]
        
        # 处理每条记录
        output_row = 2
        processed_materials = {}  # 用于去重和排序
        khwl_row_ranges = {}  # 用于记录每个KHWL_KHWLID的行范围
        
        def get_bom_tree_for_excel(cursor, bomid, level=0, visited=None):
            """递归获取BOM树形结构"""
            if visited is None:
                visited = set()
            
            if bomid in visited:
                return []
            visited.add(bomid)
            
            bom_sql = """
            SELECT b.WL_MC, a.BOM_WLID, a.BOM_SL
            FROM BOM a
            LEFT JOIN wl b ON a.BOM_WLID = b.WL_WLID
            WHERE a.BOM_BOMID = %s
            """
            log_sql(bom_sql, (bomid,))
            cursor.execute(bom_sql, (bomid,))
            results = cursor.fetchall()
            
            tree_data = []
            for row in results:
                wl_mc = row[0] if row[0] else ''
                bom_wlid = row[1]
                bom_sl = float(row[2]) if row[2] else 1.0
                
                node = {
                    'wl_wlid': bom_wlid,
                    'wl_mc': wl_mc,
                    'bom_sl': bom_sl,
                    'level': level,
                    'children': []
                }
                
                children = get_bom_tree_for_excel(cursor, bom_wlid, level + 1, visited)
                node['children'] = children
                
                tree_data.append(node)
            
            return tree_data
        
        def flatten_tree_for_excel(nodes, parent_path='', cumulative_ratio=1.0):
            """展平树形结构获取所有物料列表"""
            flat_list = []
            for i, node in enumerate(nodes):
                current_path = f"{parent_path}/{node['wl_wlid']}" if parent_path else node['wl_wlid']
                current_cumulative_ratio = cumulative_ratio * node['bom_sl']
                item = {
                    'wl_wlid': node['wl_wlid'],
                    'wl_mc': node['wl_mc'],
                    'bom_sl': node['bom_sl'],
                    'cumulative_ratio': current_cumulative_ratio,
                    'level': node['level'],
                    'path': current_path
                }
                flat_list.append(item)
                if node['children']:
                    flat_list.extend(flatten_tree_for_excel(node['children'], current_path, current_cumulative_ratio))
            return flat_list
        
        for record in records:
            KHWL_KHWLID = record['KHWL_KHWLID']
            demand_qty = record['demand_qty']
            
            conn = get_db_connection()
            if not conn:
                continue
            
            try:
                cursor = conn.cursor()
                
                # 查询KHWL获取物料ID和图号 - 获取所有匹配的结果
                khwl_sql = "SELECT khwl_wlid, khwl_tz FROM KHWL WHERE KHWL_KHWLID = %s"
                log_sql(khwl_sql, (KHWL_KHWLID,))
                cursor.execute(khwl_sql, (KHWL_KHWLID,))
                khwl_results = cursor.fetchall()  # 获取所有结果
                
                if not khwl_results:
                    output_ws.append([KHWL_KHWLID, '未找到', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
                    continue
                
                # 对每一条KHWL结果都执行后续查询
                khwl_count = len(khwl_results)
                for khwl_index, khwl_result in enumerate(khwl_results):
                    wl_wlid = khwl_result[0].strip() if isinstance(khwl_result[0], str) else khwl_result[0]
                    khwl_tz = khwl_result[1] if khwl_result[1] else ''
                    
                    # 验证根节点物料是否存在
                    verify_sql = "SELECT WL_WLID, WL_MC FROM wl WHERE WL_WLID = %s"
                    log_sql(verify_sql, (wl_wlid,))
                    cursor.execute(verify_sql, (wl_wlid,))
                    root_result = cursor.fetchone()
                    
                    if not root_result:
                        output_ws.append([KHWL_KHWLID, khwl_tz, wl_wlid, '物料不存在', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
                        continue
                    
                    # 获取BOM树
                    tree = get_bom_tree_for_excel(cursor, wl_wlid, 1)
                    
                    # 构建物料列表
                    root_node = {
                        'wl_wlid': wl_wlid,
                        'wl_mc': root_result[1],
                        'bom_sl': 1.0,
                        'cumulative_ratio': 1.0,
                        'level': 0,
                        'path': wl_wlid
                    }
                    flat_materials = [root_node]
                    flat_materials.extend(flatten_tree_for_excel(tree))
                    
                    # 获取所有物料ID
                    wl_id_list = [item['wl_wlid'].strip() if isinstance(item['wl_wlid'], str) else item['wl_wlid'] for item in flat_materials]
                    
                    for item in flat_materials:
                        if isinstance(item['wl_wlid'], str):
                            item['wl_wlid'] = item['wl_wlid'].strip()
                    
                    # 查询期初数量
                    try:
                        placeholders = ','.join(['%s'] * len(wl_id_list))
                        initial_qty_sql = f"""
                        SELECT 
                            KCSWZQC_WLID,
                            SUM(ISNULL(KCSWZQC_JCSL, 0)) AS total_jcsl
                        FROM KCSWZQC
                        WHERE KCSWZQC_WLID IN ({placeholders})
                        AND KCSWZQC_YEAR = '2019'
                        AND KCSWZQC_CKID NOT IN (208)
                        GROUP BY KCSWZQC_WLID
                        """
                        log_sql(initial_qty_sql, wl_id_list)
                        cursor.execute(initial_qty_sql, wl_id_list)
                        initial_qty_results = cursor.fetchall()
                        
                        initial_dict = {}
                        for row in initial_qty_results:
                            wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                            initial_dict[wlid] = float(row[1]) if row[1] else 0
                    except Exception as e:
                        initial_dict = {}
                    
                    # 查询库存信息
                    try:
                        placeholders = ','.join(['%s'] * len(wl_id_list))
                        stock_sql = f"""
                        SELECT 
                            KCSWZMX_WLID,
                            SUM(ISNULL(KCSWZMX_RKSL, 0)) AS total_rksl,
                            SUM(ISNULL(KCSWZMX_CKSL, 0)) AS total_cksl,
                            SUM(ISNULL(KCSWZMX_RKSL, 0) - ISNULL(KCSWZMX_CKSL, 0)) AS remaining
                        FROM KCSWZMX
                        INNER JOIN CK ON KCSWZMX.KCSWZMX_CKID = CK.ck_ckid
                        WHERE KCSWZMX_WLID IN ({placeholders})
                        AND CK.ck_yxkc = 'Y'
                        AND CK.ck_ckid != '208'
                        GROUP BY KCSWZMX_WLID
                        """
                        log_sql(stock_sql, wl_id_list)
                        cursor.execute(stock_sql, wl_id_list)
                        stock_results = cursor.fetchall()
                        
                        stock_dict = {}
                        for row in stock_results:
                            wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                            stock_dict[wlid] = {
                                'rksl': float(row[1]) if row[1] else 0,
                                'cksl': float(row[2]) if row[2] else 0,
                                'remaining': float(row[3]) if row[3] else 0
                            }
                    except Exception as e:
                        stock_dict = {}
                    
                    # 查询进料检验数据
                    try:
                        placeholders = ','.join(['%s'] * len(wl_id_list))
                        income_inspection_sql = f"""
                        SELECT jydx_wlid, SUM(ISNULL(jydx_sjsl, 0)) AS total_qty
                        FROM JYDX
                        WHERE jydx_wlid IN ({placeholders})
                        AND jydx_jylx = 10
                        AND jydx_wpid NOT IN ('zzzz', 'zzzy')
                        GROUP BY jydx_wlid
                        """
                        log_sql(income_inspection_sql, wl_id_list)
                        cursor.execute(income_inspection_sql, wl_id_list)
                        income_inspection_results = cursor.fetchall()
                        
                        income_inspection_dict = {}
                        for row in income_inspection_results:
                            wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                            income_inspection_dict[wlid] = float(row[1]) if row[1] else 0
                    except Exception as e:
                        income_inspection_dict = {}
                    
                    # 查询完工检验数据
                    try:
                        placeholders = ','.join(['%s'] * len(wl_id_list))
                        completion_inspection_sql = f"""
                        SELECT jydx_wlid, SUM(ISNULL(jydx_sjsl, 0)) AS total_qty
                        FROM JYDX
                        WHERE jydx_wlid IN ({placeholders})
                        AND jydx_jylx = 29
                        AND jydx_wpid NOT IN ('zzzz', 'zzzy')
                        GROUP BY jydx_wlid
                        """
                        log_sql(completion_inspection_sql, wl_id_list)
                        cursor.execute(completion_inspection_sql, wl_id_list)
                        completion_inspection_results = cursor.fetchall()
                        
                        completion_inspection_dict = {}
                        for row in completion_inspection_results:
                            wlid = row[0].strip() if isinstance(row[0], str) else row[0]
                            completion_inspection_dict[wlid] = float(row[1]) if row[1] else 0
                    except Exception as e:
                        completion_inspection_dict = {}
                    
                    # 合并所有信息
                    for item in flat_materials:
                        wlid = item['wl_wlid']
                        initial_qty = initial_dict.get(wlid, 0)
                        stock_info = stock_dict.get(wlid, {'rksl': 0, 'cksl': 0, 'remaining': 0})
                        income_inspection = income_inspection_dict.get(wlid, 0)
                        completion_inspection = completion_inspection_dict.get(wlid, 0)
                        
                        item['initial_qty'] = initial_qty
                        item['rksl'] = stock_info['rksl']
                        item['cksl'] = stock_info['cksl']
                        item['remaining'] = stock_info['remaining']
                        item['income_inspection'] = income_inspection
                        item['completion_inspection'] = completion_inspection
                        item['inspection_remaining'] = income_inspection - completion_inspection
                        item['total_with_initial'] = stock_info['remaining'] + initial_qty
                        item['total_available'] = item['total_with_initial'] + item['inspection_remaining']
                    
                    # 需求分析逻辑
                    root_total_available = flat_materials[0]['total_available']
                    
                    if demand_qty <= root_total_available:
                        # 根节点满足需求
                        flat_materials[0]['required_qty'] = demand_qty
                        flat_materials[0]['shortage_qty'] = 0
                        flat_materials[0]['satisfied'] = True
                        for item in flat_materials[1:]:
                            item['required_qty'] = 0
                            item['shortage_qty'] = 0
                            item['satisfied'] = True
                    else:
                        # 根节点不满足
                        flat_materials[0]['required_qty'] = demand_qty
                        root_shortage = demand_qty - root_total_available
                        flat_materials[0]['shortage_qty'] = root_shortage
                        flat_materials[0]['satisfied'] = False
                        
                        shortage_dict = {}
                        sorted_materials = sorted(flat_materials[1:], key=lambda x: x['level'])
                        
                        for item in sorted_materials:
                            parent_path = '/'.join(item['path'].split('/')[:-1])
                            parent_shortage = shortage_dict.get(parent_path, root_shortage)
                            
                            required = item['bom_sl'] * parent_shortage
                            item['required_qty'] = required
                            
                            available = item['total_available']
                            
                            if available >= required:
                                item['shortage_qty'] = 0
                                item['satisfied'] = True
                                shortage_dict[item['path']] = 0
                            else:
                                shortage = required - available
                                item['shortage_qty'] = shortage
                                item['satisfied'] = False
                                shortage_dict[item['path']] = shortage
                    
                    # 记录当前KHWL结果的起始行
                    khwl_start_row = output_row
                    khwl_color_index = khwl_index % len(light_green_colors)
                    
                    # 写入Excel
                    for item in flat_materials:
                        shortage_qty = item['shortage_qty']
                        if shortage_qty > 0:
                            status = '✗ 短缺'
                            display_value = f'短缺 {shortage_qty:.2f}'
                        else:
                            status = '✓ 满足'
                            display_value = f'{item["total_available"]:.2f}'
                        
                        output_ws.append([
                            KHWL_KHWLID, khwl_tz, item['wl_wlid'], item['wl_mc'], item['bom_sl'],
                            item['initial_qty'], item['rksl'], item['cksl'], item['remaining'], 
                            item['income_inspection'], item['completion_inspection'],
                            item['inspection_remaining'], item['total_with_initial'], 
                            item['required_qty'], display_value, status, shortage_qty, ''
                        ])
                        
                        output_row += 1
                    
                    # 当同一个KHWL_KHWLID有多条记录时，设置不同的背景颜色
                    if khwl_count > 1:
                        khwl_end_row = output_row - 1
                        for row in output_ws.iter_rows(min_row=khwl_start_row, max_row=khwl_end_row):
                            for cell in row:
                                cell.fill = light_green_colors[khwl_color_index]
                
            except Exception as e:
                import traceback
                output_ws.append([KHWL_KHWLID, '错误', '', str(e), '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
            finally:
                conn.close()
        
        # 调整列宽
        column_widths = [15, 15, 15, 35, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 15, 12, 15, 15]
        for i, width in enumerate(column_widths, 1):
            output_ws.column_dimensions[chr(64 + i)].width = width
        
        # 设置数据行样式和对齐（仅设置边框和对齐，保留已有的填充颜色）
        for row in output_ws.iter_rows(min_row=2, max_row=output_ws.max_row):
            for cell in row:
                cell.border = border
                # 数字列：6-14列和17列（当日缺料数量）
                if cell.column in range(6, 14) or cell.column == 17:
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center')
                # 只有当没有填充颜色时（即不在已设置颜色的KHWL组中），不设置额外颜色
                # 多条记录已在循环中设置了不同的背景色
        
        # 隐藏指定的列（保留数据但隐藏显示）
        # E(5): 单位用量, G(7): 入库, H(8): 出库, J(10): 进料检验, K(11): 完工检验, O(15): 可用/短缺, P(16): 状态
        columns_to_hide = ['E', 'G', 'H', 'J', 'K', 'O', 'P']
        for col_letter in columns_to_hide:
            output_ws.column_dimensions[col_letter].hidden = True
        
        # 保存到BytesIO
        output_file = BytesIO()
        output_wb.save(output_file)
        output_file.seek(0)
        
        filename = f'物料分析结果-{datetime.datetime.now().strftime("%Y%m%d%H%M%S")}.xlsx'
        
        # 使用兼容所有Flask版本的方式返回文件
        # 中文文件名需要RFC 5987编码以支持浏览器下载
        response = make_response(output_file.getvalue())
        response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; charset=utf-8'
        
        # 使用RFC 5987标准编码中文文件名
        quoted_filename = quote(filename.encode('utf-8'), safe='')
        response.headers['Content-Disposition'] = f"attachment; filename*=UTF-8''{quoted_filename}"
        return response
        
    except Exception as e:
        return jsonify({'error': f'处理失败: {str(e)}'}), 500

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)