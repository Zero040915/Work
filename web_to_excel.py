"""
网页字段自动抓取工具 - 使用 Selenium 获取指定元素并保存到 Excel
功能：使用 Selenium 直接抓取网页中的 ID 和音频时长元素，保存到 Excel（使用 openpyxl 操作 WPS Excel）
"""

import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from openpyxl import load_workbook
import os
import sys
import re
from pynput import keyboard


# 获取程序运行目录（兼容打包后的 exe）·
def get_script_dir():
    """获取脚本或 exe 所在目录"""
    if getattr(sys, 'frozen', False):
        # 如果是打包后的 exe
        return os.path.dirname(sys.executable)
    else:
        # 如果是 Python 脚本
        return os.path.dirname(os.path.abspath(__file__))


class SeleniumWebScraper:
    """使用 Selenium 直接抓取网页指定字段元素"""

    def __init__(self):
        """初始化"""
        self.is_listening = True
        self.recorded_count = 0
        self.excel_file = None
        self.workbook = None
        self.worksheet = None
        self.driver = None
        self.ctrl_pressed = False

        # 初始化 Excel 文件
        if not self.init_excel():
            raise Exception("Excel 初始化失败，无法继续运行")

        # 初始化 Selenium 浏览器（连接到任意已打开的浏览器）
        self.init_browser()

    def init_excel(self):
        """使用 openpyxl 连接到当前活动的 Excel 文件"""
        try:
            print("\n正在查找 Excel 文件...")

            # 使用正确的目录（兼容打包后的 exe）
            script_dir = get_script_dir()
            print(f"脚本目录：{script_dir}")
            # 查找 xlsx 文件，排除备份文件（包含.backup_的文件）
            xlsx_files = [f for f in os.listdir(script_dir) if f.endswith('.xlsx') and not f.startswith('~') and '.backup_' not in f]

            if not xlsx_files:
                print("✗ 未找到 Excel 文件，程序退出")
                print("  → 请将程序放在 Excel 文件同一目录下运行")
                return False

            # 使用第一个找到的 xlsx 文件
            self.excel_file = os.path.join(script_dir, xlsx_files[0])
            print(f"✓ 找到 Excel 文件：{self.excel_file}")

            # 加载工作簿
            try:
                self.workbook = load_workbook(self.excel_file)
                self.worksheet = self.workbook.active
                print(f"✓ 已加载工作簿：{os.path.basename(self.excel_file)}")
                print(f"✓ 工作表：{self.worksheet.title}")
                print(f"✓ 数据将填入：G 列 (子任务 ID), I 列 (内容 id), K 列 (音频时长), L 列 (是否有效)")

                # 检查并写入表头
                if self.worksheet['G4'].value != '子任务 ID':
                    self.worksheet['G4'] = '子任务 ID'
                    self.worksheet['I4'] = '内容 id'
                    self.worksheet['K4'] = '音频时长'
                    self.worksheet['L4'] = '是否有效'

                return True
            except Exception as e:
                print(f"✗ 加载工作簿失败：{e}")
                return False

        except Exception as e:
            print(f"✗ 初始化 Excel 失败：{e}")
            import traceback
            traceback.print_exc()
            return False

    def init_browser(self):
        """连接到当前激活的浏览器（支持 Chrome、Edge、Firefox）"""
        try:
            print("\n正在尝试连接浏览器...")

            # 方案 1: 尝试连接已开启调试模式的 Edge
            try:
                print("  → 尝试连接 Edge (调试模式 127.0.0.1:9222)...")
                options = webdriver.EdgeOptions()
                options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
                self.driver = webdriver.Edge(options=options)
                
                # 测试连接是否成功
                current_url = self.driver.current_url
                print("✓ 成功连接到 Edge 浏览器")
                print(f"  → 当前 URL: {current_url[:80]}")
                
                # 检查是否在目标页面
                if "labelx" not in current_url and "alibaba" not in current_url:
                    print("  → 当前不是标注页面，尝试切换...")
                    handles = self.driver.window_handles
                    for handle in handles:
                        self.driver.switch_to.window(handle)
                        if "labelx" in self.driver.current_url or "alibaba" in self.driver.current_url:
                            print(f"  → ✓ 已切换到标注页面")
                            break
                
                return True
            except Exception as e:
                print(f"  → Edge 连接失败：{type(e).__name__} - {e}")

            # 方案 2: 尝试连接 Chrome
            try:
                print("  → 尝试连接 Chrome (调试模式 127.0.0.1:9222)...")
                options = webdriver.ChromeOptions()
                options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
                self.driver = webdriver.Chrome(options=options)
                
                current_url = self.driver.current_url
                print("✓ 成功连接到 Chrome 浏览器")
                print(f"  → 当前 URL: {current_url[:80]}")
                
                if "labelx" not in current_url and "alibaba" not in current_url:
                    handles = self.driver.window_handles
                    for handle in handles:
                        self.driver.switch_to.window(handle)
                        if "labelx" in self.driver.current_url or "alibaba" in self.driver.current_url:
                            print(f"  → ✓ 已切换到标注页面")
                            break
                
                return True
            except Exception as e:
                print(f"  → Chrome 连接失败：{type(e).__name__} - {e}")

            # 方案 3: 启动新的 Edge 浏览器
            try:
                print("  → 启动新的 Edge 浏览器...")
                options = webdriver.EdgeOptions()
                self.driver = webdriver.Edge(options=options)
                print("✓ Edge 浏览器已启动")
                return True
            except Exception as e:
                print(f"  → 启动 Edge 失败：{type(e).__name__} - {e}")

            # 方案 4: 启动新的 Chrome 浏览器
            try:
                print("  → 启动新的 Chrome 浏览器...")
                options = webdriver.ChromeOptions()
                self.driver = webdriver.Chrome(options=options)
                print("✓ Chrome 浏览器已启动")
                return True
            except Exception as e:
                print(f"  → 启动 Chrome 失败：{type(e).__name__} - {e}")

            print("\n✗ 所有浏览器连接方案都失败了")
            print("\n请检查:")
            print("1. 是否正确启动了带调试模式的浏览器：msedge.exe --remote-debugging-port=9222")
            print("2. 浏览器是否真的在运行（查看任务管理器）")
            print("3. 端口 9222 是否被占用")
            return False

        except Exception as e:
            print(f"\n⚠ 连接浏览器失败：{type(e).__name__} - {e}")
            print("  → 将继续运行，但需要手动操作浏览器")
            return False

    def extract_field_data_from_webpage(self):
        """从当前网页中批量抓取所有 ID 和音频时长元素"""
        try:
            if not self.driver:
                print("  → 未连接浏览器，无法抓取数据")
                return []

            # 检查浏览器是否仍然连接
            try:
                # 尝试访问当前 URL 来检测连接是否有效
                self.driver.current_url
            except Exception as e:
                print(f"  → 检测到浏览器连接已断开：{type(e).__name__}")
                print("  → 尝试重新连接浏览器...")
                if not self.init_browser():
                    print("  → 重新连接失败，无法继续抓取")
                    return []
                print("  → ✓ 重新连接成功")

            # 打印当前页面信息
            print(f"  → 当前页面 URL: {self.driver.current_url}")

            # 检查是否在 about:blank 页面
            if self.driver.current_url == "about:blank":
                print("  → 当前是空白页，请切换到包含数据的网页标签页")
                # 尝试切换到第一个非空白页的标签
                try:
                    handles = self.driver.window_handles
                    if len(handles) > 1:
                        # 遍历所有标签页，找到第一个非空白页
                        for handle in handles:
                            self.driver.switch_to.window(handle)
                            if self.driver.current_url != "about:blank":
                                print(f"  → ✓ 已切换到标签页：{self.driver.current_url[:80]}")
                                break
                except Exception as e:
                    print(f"  → 切换标签页失败：{e}")

            # 从 URL 中提取 subTaskId
            subtask_id = ""
            if 'subTaskId=' in self.driver.current_url:
                # 先获取 subTaskId= 后面的所有内容
                temp_subtask_id = self.driver.current_url.split('subTaskId=')[-1]
                # 只提取前面的数字，遇到非数字字符就停止
                match = re.match(r'(\d+)', temp_subtask_id)
                if match:
                    subtask_id = match.group(1)
                print(f"  → 提取到 subTaskId: {subtask_id}")

            # 批量抓取所有 ID 和音频时长
            all_data = []

            # 先找到所有完整的条目（labelRender-item）
            items = self.driver.find_elements(By.CSS_SELECTOR, "div.labelRender-item")
            print(f"  → 找到 {len(items)} 个完整条目")

            # 一次性滚动到最后一个元素，加快处理速度
            if items:
                last_item = items[-1]
                self.driver.execute_script("arguments[0].scrollIntoView(false);", last_item)
                time.sleep(1)   # 等待一次加载完成

                # 再滚动回顶部，确保所有内容都已加载
                self.driver.execute_script("window.scrollTo(0, 0);")
                time.sleep(0.5)

            # 直接遍历所有条目抓取数据，不再逐个滚动
            for i, item in enumerate(items):
                try:
                    # 临时变量存储当前条目的数据
                    current_id = None
                    current_duration = None
                    current_status = None
                    
                    # 标记是否找到数据
                    found_id = False
                    found_duration = False
                    found_status = False

                    # 直接在条目内查找 ID
                    try:
                        # 方法 1: 查找包含 "id" 标签的元素
                        try:
                            # 使用 JavaScript 找到 id 标签后面的内容
                            js_find_id = """
                            var item = arguments[0];
                            var idValue = null;
                            
                            // 查找所有包含文本的节点
                            var walker = document.createTreeWalker(
                                item,
                                NodeFilter.SHOW_TEXT,
                                null,
                                false
                            );
                            
                            var foundIdLabel = false;
                            var node;
                            while (node = walker.nextNode()) {
                                var text = node.textContent.trim();
                                
                                // 如果找到 "id" 标签
                                if (text === 'id') {
                                    foundIdLabel = true;
                                    continue;
                                }
                                
                                // 如果前一个是 id 标签，且当前节点有内容
                                if (foundIdLabel && text && text.length >= 10) {
                                    // 检查是否是 ID 格式（字母数字组合，无中文）
                                    if (!/[\u4e00-\u9fff]/.test(text)) {
                                        idValue = text;
                                        break;
                                    }
                                }
                            }
                            
                            return idValue;
                            """
                            
                            current_id = self.driver.execute_script(js_find_id, item)
                            
                            if current_id:
                                current_id = current_id.strip()
                                print(f"  ✓ 条目 [{i+1}] ID: {current_id}")
                                found_id = True
                        
                        except Exception as e:
                            print(f"  → JavaScript 方式查找 ID 失败：{e}")
                        
                        # 备用方法：查找有 data-spm-anchor-id 属性的 div
                        if not current_id:
                            anchor_divs = item.find_elements(By.CSS_SELECTOR, "div[data-spm-anchor-id]")
                            
                            for anchor_div in anchor_divs:
                                text = anchor_div.text.strip()
                                if not text:
                                    text = anchor_div.get_attribute("textContent").strip()
                                
                                text = text.strip()
                                
                                # 排除无效文本
                                if text in ['id', '文本', '您好', '嗯好的', '嗯，好的。', '有效', '无效', '特殊']:
                                    continue
                                
                                # 排除包含汉字的文本
                                if re.search(r'[\u4e00-\u9fff]', text):
                                    continue
                                
                                # 排除太短的文本
                                if len(text) < 10:
                                    continue
                                
                                current_id = text
                                print(f"  ✓ 条目 [{i+1}] ID (data-spm): {current_id}")
                                found_id = True
                                break
                    except Exception as e:
                        pass

                    # 直接在条目内查找 audio
                    try:
                        audio_elem = item.find_element(By.TAG_NAME, "audio")
                        if audio_elem:
                            duration = self.driver.execute_script("return arguments[0].duration", audio_elem)
                            # 修改：允许 0 秒的音频时长
                            if duration is not None:
                                current_duration = int(duration)
                                print(f"  → 条目 [{i+1}] 音频：{current_duration} 秒")
                                found_duration = True
                    except:
                        pass

                    # 查找选中的状态按钮
                    try:
                        js_script = """
                        var item = arguments[0];
                        var checkedWrapper = item.querySelector('.ant-v5-radio-wrapper-checked');
                        if (checkedWrapper) {
                            var labelSpan = checkedWrapper.querySelector('.ant-v5-radio-label');
                            if (labelSpan) {
                                return labelSpan.textContent.trim();
                            }
                        }
                        return '';
                        """
                        current_status = self.driver.execute_script(js_script, item)
                        if current_status:
                            print(f"  → 条目 [{i+1}] 状态：{current_status}")
                            found_status = True
                    except Exception as e:
                        pass

                    # 只要 ID 和状态存在，就添加到列表（允许音频时长为 0）
                    if current_id and current_status and current_duration is not None:
                        all_data.append((current_id, current_duration, current_status, subtask_id))
                    else:
                        # 显示缺失的数据
                        missing = []
                        if not found_id:
                            missing.append('ID')
                        if not found_status:
                            missing.append('状态')
                        if not found_duration:
                            missing.append('音频时长')
                        print(f"  ⚠ 条目 [{i+1}] 数据不完整：缺少 {', '.join(missing)}")

                except Exception as e:
                    print(f"  → 处理条目 [{i+1}] 失败：{e}")

            print(f"  → 总共抓取到 {len(all_data)} 条完整数据")
            return all_data

        except Exception as e:
            print(f"✗ 从网页抓取数据失败：{e}")
            return []

    def on_press(self, key):
        """键盘按键事件处理"""
        try:
            # 检测 F12 键
            if key == keyboard.Key.f12:
                # 记录开始时间
                start_time = time.time()

                print("\n" + "="*50)
                print("✓✓✓ 检测到 F12 键！执行数据抓取...")
                print("="*50)

                # 检查浏览器是否连接
                if not self.driver:
                    print("  → 检测到浏览器未连接，正在尝试重新连接...")
                    if not self.init_browser():
                        print("  → ✗ 浏览器连接失败，无法继续抓取")
                        return
                    print("  → ✓ 浏览器连接成功")

                # 关键：找到包含 subTaskId 的标注页面
                try:
                    current_url = self.driver.current_url
                    print(f"  → 当前 URL: {current_url}")
                except Exception as e:
                    print(f"  → 获取 URL 失败：{type(e).__name__} - {e}")
                    print("  → 尝试重新连接浏览器...")
                    if not self.init_browser():
                        print("  → ✗ 重新连接失败")
                        return
                    current_url = self.driver.current_url
                    print(f"  → 当前 URL: {current_url}")

                # 如果当前 URL 不包含 subTaskId，说明不是标注页面，需要查找正确的标签页
                if not current_url or 'subTaskId=' not in current_url:
                    print("  → 当前不是标注页面，正在查找标注页面...")
                    try:
                        handles = self.driver.window_handles

                        # 遍历所有标签页，找到包含 subTaskId 的页面
                        for handle in handles:
                            try:
                                self.driver.switch_to.window(handle)
                                if 'subTaskId=' in self.driver.current_url:
                                    current_url = self.driver.current_url
                                    print(f"  → ✓ 已切换到标注页面")
                                    break
                            except Exception as e:
                                continue
                    except Exception as e:
                        print(f"  → 切换标签页失败：{e}")
                else:
                    print(f"  → ✓ 当前已在标注页面")

                print(f"  → 准备抓取当前标签页的数据...")

                # 先从网页批量抓取数据
                all_data = self.extract_field_data_from_webpage()

                if all_data:
                    # 使用切片赋值一次性批量保存到 Excel
                    success = self.save_all_data_at_once(all_data)
                    
                    if success:
                        success_count = len(all_data)
                        
                        # 计算耗时
                        elapsed_time = time.time() - start_time
                        
                        self.recorded_count += success_count
                        print(f"\n✓✓✓ 批量保存完成！共保存 {success_count}/{len(all_data)} 条数据")
                        print(f"✓ 总计已记录 {self.recorded_count} 条数据")
                        print(f"⏱️  本次耗时：{elapsed_time:.2f} 秒")
                else:
                    print("⚠ 未获取到数据，请检查浏览器连接和网页内容")

            # 按 Esc 键退出
            elif key == keyboard.Key.esc:
                print("\n正在退出...")
                self.is_listening = False
                return False  # 停止监听器

        except Exception as e:
            print(f"✗ 按键处理失败：{e}")

    def on_release(self, key):
        """键盘释放事件处理"""
        try:
            # 按 Esc 键退出
            if key == keyboard.Key.esc:
                self.is_listening = False
                return False  # 停止监听器
                
        except Exception as e:
            print(f"✗ 按键释放处理失败：{e}")

    def start_listener(self):
        """启动监听器"""
        print("=" * 60)
        print("网页字段自动抓取工具 - Selenium 版")
        print("=" * 60)
        print("\n使用方法：")
        print("1. 确保浏览器已打开包含目标数据的网页")
        print("2. 按 F12 键触发数据抓取")
        print("3. 系统会自动抓取网页中的 ID、音频时长和有效/无效/特殊状态")
        print("4. 数据会自动保存到 Excel 的 G 列 (子任务 ID), I 列 (内容 id), K 列 (音频时长), L 列 (是否有效)")
        print("5. 按 Esc 键退出程序")
        print("=" * 60)
        print("\n提示：")
        print("- 按一次 F12 即可抓取数据，可以重复使用")
        print("=" * 60)
        print("\n✓ 监听中...\n")

        # 启动键盘监听（同时监听按下和释放事件）
        with keyboard.Listener(on_press=self.on_press, on_release=self.on_release) as listener:
            listener.join()

    def save_all_data_at_once(self, all_data):
        """使用切片赋值一次性将所有数据保存到 Excel"""
        try:
            if not self.worksheet or not all_data:
                print("✗ Excel worksheet 未初始化或没有数据")
                return False

            # 获取当前已使用的行数
            max_row = self.worksheet.max_row
            
            # 从第 5 行开始写入（第 4 行是表头）
            start_row = max(max_row + 1, 5) if max_row >= 5 else 5
            
            # 如果第 5 行已经有数据，找到第一个空白行
            if max_row >= 5:
                for row in range(5, max_row + 2):
                    if self.worksheet[f'G{row}'].value is None:
                        start_row = row
                        break
            
            print(f"\n→ 准备从第 {start_row} 行批量写入 {len(all_data)} 条数据")
            
            # 分离各列数据
            subtask_ids = [item[3] for item in all_data]  # subTaskId
            content_ids = [item[0] for item in all_data]  # id_value
            durations = [float(item[1]) for item in all_data]  # duration_value
            statuses = [item[2] for item in all_data]  # status_value
            
            # 使用切片赋值一次性写入各列数据（正确的 openpyxl 切片赋值方式）
            # G 列：子任务 ID
            for i, subtask_id in enumerate(subtask_ids, start_row):
                self.worksheet[f'G{i}'] = subtask_id if subtask_id else None
            
            # I 列：内容 id
            for i, content_id in enumerate(content_ids, start_row):
                self.worksheet[f'I{i}'] = content_id if content_id else None
            
            # K 列：音频时长
            for i, duration in enumerate(durations, start_row):
                self.worksheet[f'K{i}'] = duration if duration else None
            
            # L 列：是否有效
            for i, status in enumerate(statuses, start_row):
                self.worksheet[f'L{i}'] = status if status else None
            
            print(f"  → ✓ 使用批量赋值完成数据写入")
            print(f"  → ✓ 写入范围：G{start_row}:L{start_row + len(all_data) - 1}")
            
            # 保存工作簿前先创建备份
            try:
                import shutil
                # 获取目录和文件名
                excel_dir = os.path.dirname(self.excel_file)
                excel_name = os.path.basename(self.excel_file)
                base_name = os.path.splitext(excel_name)[0]  # 不含扩展名的文件名
                
                # 查找旧的备份文件并删除（保持只有一个备份）
                backup_pattern = base_name + '.backup_'
                for file in os.listdir(excel_dir):
                    if file.startswith(backup_pattern) and file.endswith('.xlsx'):
                        old_backup = os.path.join(excel_dir, file)
                        try:
                            os.remove(old_backup)
                            print(f"  → ✓ 已删除旧备份：{file}")
                        except Exception as e:
                            print(f"  → ⚠ 删除旧备份失败：{e}")
                
                # 创建新的备份文件
                backup_file = self.excel_file.replace('.xlsx', '.backup_' + time.strftime('%Y%m%d_%H%M%S') + '.xlsx')
                shutil.copy2(self.excel_file, backup_file)
                print(f"  → ✓ 已创建备份：{os.path.basename(backup_file)}")
            except Exception as backup_error:
                print(f"  → ⚠ 创建备份失败：{backup_error}")
                print(f"  → 继续保存，但请注意风险")
            
            try:
                self.workbook.save(self.excel_file)
                print(f"  → ✓ 已保存工作簿：{os.path.basename(self.excel_file)}")
                return True
            except Exception as e:
                print(f"  → ✗ 保存工作簿失败：{type(e).__name__} - {e}")
                print(f"  → 可从备份文件恢复数据")
                return False

        except Exception as e:
            print(f"\n✗ 批量保存到 Excel 失败：{type(e).__name__} - {e}")
            import traceback
            traceback.print_exc()
            return False

    def stop(self):
        """停止监听"""
        self.is_listening = False


def main():
    """主函数"""
    print("\n🚀 网页字段自动抓取工具 - Selenium 版")
    print("使用 Selenium 直接抓取网页中的 ID 和音频时长元素\n")
    print("使用前请确保：")
    print("1. Excel 已打开并选中要填充的工作表")
    print("2. 第 4 行 G 列=子任务 ID，I 列=内容 id，K 列=音频时长，L 列=是否有效")
    print("3. 浏览器已打开包含目标数据的网页")
    print("\n功能说明：")
    print("- 抓取内容 ID、音频时长和状态按钮")
    print("- 从 URL 中提取子任务 ID")
    print("- 按 Ctrl+C 组合键触发数据抓取\n")

    # 创建监听器
    recorder = SeleniumWebScraper()

    # 启动监听
    try:
        recorder.start_listener()
    except KeyboardInterrupt:
        print("\n正在退出...")
        recorder.stop()
        print(f"✓ 共记录 {recorder.recorded_count} 条数据")
        print("✓ 再见！")

if __name__ == '__main__':
    main()