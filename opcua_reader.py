import pandas as pd
from opcua import Client, ua
from flask import Flask, render_template, jsonify, request
import logging
from datetime import datetime, timezone
import subprocess
import os
import atexit
import signal
import sys
import webbrowser

app = Flask(__name__)

# 语言控制变量：TRUE 为英文，FALSE 为中文
USE_ENGLISH = True

# OPC UA服务器地址
server_url = "opc.tcp://192.168.2.10:4840"

# 配置日志记录
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# 从文本文件加载产品规格
def load_product_specs(file_path):
    """从文本文件加载产品规格"""
    specs = {}
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line:
                    key, value = line.split(',')
                    specs[int(key)] = value
    except Exception as e:
        logger.error(f"Failed to load product specs from {file_path}: {e}")
    return specs

# 定义产品规格文件路径
product_specs_file = os.path.join(app.root_path, 'product_specs.txt')
product_specs = load_product_specs(product_specs_file)

# 从文本文件加载 RejectINT 名称
def load_reject_names(file_path):
    """从文本文件加载 RejectINT 名称"""
    names = {}
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line:
                    key, value = line.split(',', 1)  # 假设文件格式为 "编号,名称"
                    names[int(key)] = value
    except Exception as e:
        logger.error(f"Failed to load reject names from {file_path}: {e}")
    return names

# 定义 RejectINT 名称文件路径
reject_names_file = os.path.join(app.root_path, 'reject_names.txt')
reject_names = load_reject_names(reject_names_file)

def read_alarm_names_from_excel(file_path):
    df = pd.read_excel(file_path)
    data_start_index = 0
    alarm_info = {}
    for index, row in df[data_start_index:].iterrows():
        # 第一行
        alarm_id = row[df.columns[0]]
        # 第二行
        alarm_type = row[df.columns[1]]
        # 第三行
        alarm_name = row[df.columns[2]]
        # 报警信号和报警列表错一位
        adjusted_alarm_id = alarm_id - 1
        # 拼接编号和报警信息
        full_alarm_message = f"{adjusted_alarm_id + 1} {alarm_name}"
        alarm_info[adjusted_alarm_id] = {
            'message': full_alarm_message,
            'type': alarm_type
        }
    return alarm_info

# 读取 Excel 文件生成报警信息字典
alarm_names = read_alarm_names_from_excel('HMIAlarms.xlsx')

# 定义变量数量配置字典
variable_config = {
    'Alarmword': 100,
    'testlreal': 5,
    'plc_time': 2,
    'RejectINT': 50,
    'AlarmDispaly': 500,
    'inputbool': 200,  # 新增inputbool数组配置，大小为200（0到199索引）
    'inputlreal': 200  # 新增inputlreal数组配置，大小为200（0到199索引）
}

# OPC UA 客户端类
class OpcUaClient:
    def __init__(self, url):
        self.url = url
        self.client = Client(url)
        self.connected = False

    def connect(self, max_retries=3):
        if self.connected:
            return True
            
        retry_count = 0
        while retry_count < max_retries and not self.connected:
            try:
                self.client.connect()
                self.connected = True
                logger.info("Connected to OPC UA server")
                return True
            except Exception as e:
                retry_count += 1
                logger.error(f"Failed to connect to OPC UA server (attempt {retry_count}/{max_retries}): {e}")
                import time
                time.sleep(2)  # 等待2秒后重试
        
        logger.error(f"Failed to connect to OPC UA server after {max_retries} attempts")
        return False

    def disconnect(self):
        try:
            # 确保只在已连接状态下尝试断开
            if self.connected:
                self.client.disconnect()
                self.connected = False
                logger.info("Disconnected from OPC UA server")
                # 额外的清理步骤
                if hasattr(self.client, '_uasocket') and self.client._uasocket:
                    try:
                        self.client._uasocket.close()
                    except:
                        pass
        except Exception as e:
            logger.error(f"Failed to disconnect from OPC UA server: {e}")
            # 即使出错，也要将状态设置为断开
            self.connected = False

    def read_values(self,
                    read_alarmword=True,
                    read_testlreal=True,
                    read_plc_time=True,
                    read_reject_int=True,
                    read_alarm_display=True,
                    read_inputbool=True,
                    read_inputlreal=True):
        if not self.connected:
            self.connect()
        try:
            nodes = []
            if read_alarmword:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."Alarmword"[{j}]') for j in range(variable_config['Alarmword'])]
            if read_testlreal:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."testlreal"[{i}]') for i in range(variable_config['testlreal'])]
            if read_plc_time:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."plc_time"[{k}]') for k in range(variable_config['plc_time'])]
            if read_reject_int:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."RejectINT"[{m}]') for m in range(variable_config['RejectINT'])]
            if read_alarm_display:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."AlarmDispaly"[{n}]') for n in range(variable_config['AlarmDispaly'])]
            if read_inputbool:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."inputbool"[{p}]') for p in range(variable_config['inputbool'])]
            if read_inputlreal:
                nodes += [self.client.get_node(f'ns=3;s="数据块1"."inputlreal"[{q}]') for q in range(variable_config['inputlreal'])]

            values = self.client.get_values(nodes)

            for i, value in enumerate(values):
                if value is None:
                    logger.warning(f"Failed to read value for node {nodes[i].nodeid}")

            alarms = []
            current_time = datetime.now(timezone.utc)
            if read_alarmword:
                for j, value in enumerate(values[:variable_config['Alarmword']]):
                    for i in range(16):
                        if (value >> i) & 1:
                            alarm_index = j * 16 + i
                            if alarm_index in alarm_names:
                                alarms.append({
                                    'message': alarm_names[alarm_index]['message'],
                                    'type': alarm_names[alarm_index]['type'],
                                    'timestamp': current_time.isoformat()
                                })

            alarms.sort(key=lambda x: x['timestamp'], reverse=True)

            # 动态计算值的偏移量
            offset = 0
            if read_alarmword:
                offset += variable_config['Alarmword']

            # 获取testlreal值
            product_count = defective_count = pass_rate = machine_speed = product_spec = None
            if read_testlreal:
                product_count, defective_count, pass_rate, machine_speed, product_spec = values[offset:offset + 5]
                offset += 5

            # 获取plc_time值
            current_time, downtime = None, None
            if read_plc_time:
                current_time, downtime = values[offset:offset + 2]
                offset += 2

            # 获取RejectINT值
            reject_int = None
            if read_reject_int:
                reject_int = values[offset:offset + variable_config['RejectINT']]
                offset += variable_config['RejectINT']

            # 获取AlarmDisplay值
            alarm_display = None
            alarm_display_triggered = False
            if read_alarm_display:
                alarm_display = values[offset:offset + variable_config['AlarmDispaly']]
                alarm_display_triggered = any(alarm_display)
                offset += variable_config['AlarmDispaly']

            # 获取inputbool值
            inputbool = None
            if read_inputbool:
                inputbool = values[offset:offset + variable_config['inputbool']]
                offset += variable_config['inputbool']

            # 获取inputlreal值
            inputlreal = None
            if read_inputlreal:
                inputlreal = values[offset:]

            return {
                'product_count': product_count,
                'defective_count': defective_count,
                'pass_rate': pass_rate,
                'machine_speed': machine_speed,
                'product_spec': product_specs.get(int(product_spec), '未知') if product_spec is not None else '未知',
                'current_time': current_time,
                'downtime': downtime,
                'alarms': alarms,
                'reject_int': reject_int,
                'alarm_display': alarm_display,
                'alarm_display_triggered': alarm_display_triggered,
                'reject_names': reject_names,
                'inputbool': inputbool,
                'inputlreal': inputlreal
            }
        except Exception as e:
            logger.error(f"Failed to read values from OPC UA server: {e}")
            self.connected = False
            raise

    def write_inputbool(self, index, value):
        """写入单个inputbool变量"""
        if not self.connected:
            self.connect()
        try:
            node = self.client.get_node(f'ns=3;s="数据块1"."inputbool"[{index}]')
            data_value = ua.DataValue(ua.Variant(value, ua.VariantType.Boolean))
            node.set_data_value(data_value)
            logger.info(f"Successfully wrote {value} to inputbool[{index}]")
            return True
        except Exception as e:
            logger.error(f"Error writing to inputbool[{index}]: {e}")
            return False
        except Exception as e:
            logger.error(f"Failed to write values from OPC UA server: {e}")
            self.connected = False
            raise
    
    def write_inputlreal(self, index, value):
        """写入单个inputlreal变量"""
        if not self.connected:
            self.connect()
        try:
            node = self.client.get_node(f'ns=3;s="数据块1"."inputlreal"[{index}]')
            data_value = ua.DataValue(ua.Variant(value, ua.VariantType.Double))
            node.set_data_value(data_value)
            logger.info(f"Successfully wrote {value} to inputlreal[{index}]")
            return True
        except Exception as e:
            logger.error(f"Error writing to inputlreal[{index}]: {e}")
            return False
        except Exception as e:
            logger.error(f"Failed to write values from OPC UA server: {e}")
            self.connected = False
            raise

# 创建 OPC UA 客户端实例
opcua_client = OpcUaClient(server_url)

@app.route('/')
def index():
    return render_template('index.html', use_english=USE_ENGLISH)

@app.route('/alarms')
def alarms():
    return render_template('alarm.html', use_english=USE_ENGLISH)

@app.route('/new_alarm_page')
def new_alarm_page():
    return render_template('new_alarm_page.html', use_english=USE_ENGLISH)

@app.route('/input_controls')
def input_controls():
    return render_template('input_controls.html')

@app.route('/input_data')
def input_data():
    try:
        if not opcua_client.connected:
            opcua_client.connect()
        # 只读取输入控制页面需要的数据
        data = opcua_client.read_values(
            read_alarmword=False, 
            read_testlreal=False, 
            read_plc_time=False, 
            read_reject_int=False, 
            read_alarm_display=False
        )
        return jsonify(data)
    except Exception as e:
        logger.error(f"Error reading input data: {e}")
        return jsonify({'error': str(e)})

@app.route('/alarms_data')
def alarms_data():
    try:
        if not opcua_client.connected:
            opcua_client.connect()
        # 只读取主页面需要的数据，不读取inputbool和inputlreal数组以减少请求数据量
        data = opcua_client.read_values(read_inputbool=False, read_inputlreal=False)
        return jsonify(data)
    except Exception as e:
        logger.error(f"Error reading values: {e}")
        return jsonify({'error': str(e)})

@app.route('/write_inputbool', methods=['POST'])
def write_inputbool():
    try:
        index = int(request.form['index'])
        value = request.form['value'].lower() == 'true'
        success = opcua_client.write_inputbool(index, value)
        if success:
            return jsonify({'success': True})
        else:
            return jsonify({'success': False, 'error': 'Failed to write value'})
    except Exception as e:
        logger.error(f"Error writing inputbool: {e}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/write_inputlreal', methods=['POST'])
def write_inputlreal():
    try:
        index = int(request.form['index'])
        value = float(request.form['value'])
        success = opcua_client.write_inputlreal(index, value)
        if success:
            return jsonify({'success': True})
        else:
            return jsonify({'success': False, 'error': 'Failed to write value'})
    except Exception as e:
        logger.error(f"Error writing inputlreal: {e}")
        return jsonify({'success': False, 'error': str(e)})

@app.route('/save_alarm_positions', methods=['POST'])
def save_alarm_positions():
    data = request.get_json()
    save_positions_to_file(data)
    return jsonify({'status': 'success'})

@app.route('/load_alarm_positions', methods=['GET'])
def load_alarm_positions():
    positions = load_positions_from_file()
    return jsonify(positions)

def save_positions_to_file(data):
    with open(os.path.join(app.root_path, 'alarm_positions.txt'), 'w') as f:
        for item in data:
            # 添加width、height和shape字段，设置默认值
            width = item.get('width', '30px')
            height = item.get('height', '30px')
            shape = item.get('shape', 'circle')
            f.write(f"{item['id']},{item['left']},{item['top']},{item['annotation']},{width},{height},{shape}\n")

def load_positions_from_file():
    positions = []
    try:
        with open(os.path.join(app.root_path, 'alarm_positions.txt'), 'r') as f:
            for line in f:
                parts = line.strip().split(',')
                # 确保向后兼容，即使文件中没有width、height和shape字段
                width = parts[4] if len(parts) > 4 else '30px'
                height = parts[5] if len(parts) > 5 else '30px'
                shape = parts[6] if len(parts) > 6 else 'circle'
                positions.append({
                    'id': int(parts[0]),
                    'left': parts[1],
                    'top': parts[2],
                    'annotation': parts[3],
                    'width': width,
                    'height': height,
                    'shape': shape
                })
    except FileNotFoundError:
        pass

    # 确保每个报警灯都有一个默认注释
    for i in range(500):
        if i >= len(positions):
            positions.append({
                'id': i,
                'left': '0px',
                'top': '0px',
                'annotation': f'默认注释{i + 1}'
            })
        elif not positions[i].get('annotation'):
            positions[i]['annotation'] = f'默认注释{i + 1}'

    return positions

def close_client():
    try:
        # 调用增强版的disconnect方法
        opcua_client.disconnect()
        logger.info("OPC UA client resources released")
    except Exception as e:
        logger.error(f"Error during client cleanup: {e}")

def open_browser():
     webbrowser.open("http://127.0.0.1:5000/")

def save_positions_on_exit():
    try:
        positions = load_positions_from_file()
        save_positions_to_file(positions)
        logger.info('Positions saved on exit')
    except Exception as e:
        logger.error(f'Error saving positions on exit: {e}')
        # 即使保存失败，也不应该阻止程序退出

def signal_handler(sig, frame):
    print('Exiting gracefully...')
    signal_name = 'SIGINT' if sig == signal.SIGINT else 'SIGTERM'
    logger.info(f'Received {signal_name}, initiating shutdown sequence')
    
    # 保存位置信息
    try:
        save_positions_on_exit()
        logger.info('Positions saved successfully')
    except Exception as e:
        logger.error(f'Error saving positions: {e}')
    
    # 关闭OPC UA客户端连接
    try:
        close_client()
        logger.info('OPC UA client closed')
    except Exception as e:
        logger.error(f'Error closing OPC UA client: {e}')
    
    # 强制退出程序，确保不留下任何子进程
    logger.info('Shutdown sequence completed')
    sys.exit(0)

# 注册程序退出时的回调函数
atexit.register(save_positions_on_exit)
signal.signal(signal.SIGINT, signal_handler)
signal.signal(signal.SIGTERM, signal_handler)

def main():
    try:
        if os.environ.get('WERKZEUG_RUN_MAIN') == 'true':
            # 这是 Flask 内部启动子进程时的环境变量
            # 子进程启动时不打开浏览器
            pass
        else:
            open_browser()
        
        # 配置Flask服务器以允许正确关闭
        app.config['SERVER_SHUTDOWN_TIMEOUT'] = 5  # 设置关闭超时
        # 绑定到127.0.0.1并设置threaded=True以支持多线程但不创建额外进程
        # 在生产环境中使用threaded=True而不是多进程
        app.run(debug=False, host='0.0.0.0', port=5000, threaded=True)
    except KeyboardInterrupt:
        logger.info('Keyboard interrupt received, shutting down server')
    except Exception as e:
        logger.error(f'Error in main function: {e}')
    finally:
        # 确保资源释放
        close_client()
        logger.info('Application resources released')

if __name__ == '__main__':
    main()