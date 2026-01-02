import pandas as pd
import requests
import time
import os
from typing import Optional, Dict, List


# ================= 配置区域 (Configuration) =================

class Config:
    # 高德地图 Web服务 API Key
    AMAP_KEY = '0a716a784475b802b1416c4dbae81524'  # <--- 请替换为你的 Key

    # 文件路径
    INPUT_FILE = 'file/process.xlsx'  # 输入文件路径
    OUTPUT_FILE = 'file/高德地图导入专用.xlsx'  # 输出文件路径

    # 输入文件设置
    SHEET_NAME = 0  # 可以是数字(索引)或字符串(Sheet名字)，默认读取第一个Sheet
    COL_NAME_COMPANY = '公司抬头'  # Excel中包含地址/名称的列名

    # 敏感词清洗字典
    SENSITIVE_WORDS = {
        "内衣": "服饰",
        "坟": "站"
    }

    # 颜色映射逻辑 (对应你提供的 Excel 颜色表 1-8)
    # 逻辑：我们将按省份循环分配这8种颜色
    MAX_COLOR_INDEX = 8

    # 图标设置 (根据截图: 1=蓝色水滴外轮廓, 15=星号填充)
    DEFAULT_ICON_OUTER = 1
    DEFAULT_ICON_INNER = 15


# ================= 核心逻辑模块 =================

class DataLoader:
    """模块A: 负责文件的读取与预处理"""

    @staticmethod
    def load_excel(file_path: str, sheet_name=0) -> pd.DataFrame:
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"未找到文件: {file_path}")
        print(f"📂 正在读取文件: {file_path} (Sheet: {sheet_name})...")
        try:
            return pd.read_excel(file_path, sheet_name=sheet_name)
        except Exception as e:
            raise Exception(f"读取 Excel 失败: {str(e)}")

    @staticmethod
    def clean_text(text: str) -> str:
        if not isinstance(text, str): return str(text)
        for old, new in Config.SENSITIVE_WORDS.items():
            text = text.replace(old, new)
        return text


class AmapService:
    """模块B: 负责与高德API交互"""
    BASE_URL = 'https://restapi.amap.com/v3/place/text'

    @classmethod
    def get_coordinate(cls, keywords: str) -> Optional[Dict]:
        """查询单个地点的经纬度和行政区划"""
        clean_keywords = DataLoader.clean_text(keywords)
        params = {
            'key': Config.AMAP_KEY,
            'keywords': clean_keywords,
            'offset': 1,
            'page': 1,
            'extensions': 'all'
        }

        try:
            response = requests.get(cls.BASE_URL, params=params, timeout=5)
            data = response.json()

            if data.get("status") == "1" and int(data.get("count", 0)) > 0:
                poi = data["pois"][0]
                lng, lat = poi.get("location", "0,0").split(',')
                return {
                    "raw_name": keywords,  # 原始名称
                    "clean_name": poi.get("name"),  # 高德标准名称
                    "lng": float(lng),
                    "lat": float(lat),
                    "address": f"{poi.get('pname')}{poi.get('cityname')}{poi.get('adname')}{poi.get('address')}",
                    "province": poi.get("pname"),
                    "city": poi.get("cityname"),
                    "adname": poi.get("adname")
                }
        except requests.exceptions.RequestException:
            print(f"⚠️ 网络请求失败: {keywords}")
        except Exception as e:
            print(f"⚠️ 解析错误: {keywords} - {e}")
        return None


class StyleManager:
    """模块C: 负责样式、颜色和文件夹分类策略"""

    def __init__(self):
        self.province_color_map = {}
        self.current_color_index = 1

    def get_color_code(self, province: str) -> int:
        """
        根据省份返回 1-8 的颜色代码。
        如果是新出现的省份，分配下一个颜色；如果是已知省份，返回已有颜色。
        """
        if pd.isna(province) or province == "":
            return 1

        if province not in self.province_color_map:
            self.province_color_map[province] = self.current_color_index
            # 循环颜色 1 -> 8 -> 1
            self.current_color_index = (self.current_color_index % Config.MAX_COLOR_INDEX) + 1

        return self.province_color_map[province]

    def get_folder_name(self, info: Dict) -> str:
        """策略：文件夹优先使用'省份'，如果为空则使用'默认文件夹'"""
        prov = info.get("province", "")
        return prov if prov else "未分类地点"


class DataProcessor:
    """主处理器：串联各个模块"""

    def __init__(self):
        self.style_manager = StyleManager()

    def run(self):
        # 1. 加载数据
        df_raw = DataLoader.load_excel(Config.INPUT_FILE, Config.SHEET_NAME)
        total_count = len(df_raw)
        processed_data = []

        print(f"🚀 开始处理 {total_count} 条数据...")

        # 2. 遍历查询
        for index, row in df_raw.iterrows():
            company_name = row.get(Config.COL_NAME_COMPANY)
            if pd.isna(company_name):
                continue

            info = AmapService.get_coordinate(company_name)

            if info:
                # 3. 生成样式数据
                color_code = self.style_manager.get_color_code(info['province'])
                folder_name = self.style_manager.get_folder_name(info)

                # 构造符合高德导入模版的数据行
                entry = {
                    "名称": info['clean_name'],
                    "*经度": info['lng'],
                    "*纬度": info['lat'],
                    "*地址": info['address'],
                    # 颜色 1-8
                    "颜色": color_code,
                    # 按照截图，外轮廓和填充物可能是同一个单元格或分开，通常导入模版只需写数字
                    # 若模版是单列 "图标(外轮廓)/图标(填充物)"，通常填入对应ID即可。
                    # 这里我们分别列出，适配不同版本的模版
                    "图标(外轮廓)/图标(填充物)": Config.DEFAULT_ICON_OUTER,
                    "描述": f"原名: {info['raw_name']}\n区域: {info['province']}-{info['city']}",
                    "文件夹": folder_name
                }
                processed_data.append(entry)

            # 进度条打印
            if (index + 1) % 10 == 0 or (index + 1) == total_count:
                print(f"⏳ 进度: {index + 1}/{total_count} (成功匹配: {len(processed_data)})")
                time.sleep(0.1)  # 避免QPS过高被封

        # 4. 生成最终 DataFrame
        df_result = pd.DataFrame(processed_data)

        # 5. 排序优化 (按省份 -> 城市 排序，这样导入后列表是整齐的)
        if not df_result.empty:
            df_result = df_result.sort_values(by=['文件夹', '名称'])

        # 6. 导出
        print(f"💾 正在保存结果到: {Config.OUTPUT_FILE}")
        df_result.to_excel(Config.OUTPUT_FILE, index=False)
        print("\n✅ 处理完成！")
        print(f"   - 总输入: {total_count}")
        print(f"   - 成功生成: {len(df_result)}")
        print(f"   - 省份颜色已自动分配 (共 {len(self.style_manager.province_color_map)} 个省份)")


if __name__ == '__main__':
    # 请确保已在 Config 类中填入你的 API KEY
    if Config.AMAP_KEY == '':
        print("❌ 错误: 请先在代码的 Config 区域填入你的高德 API Key")
    else:
        processor = DataProcessor()
        processor.run()