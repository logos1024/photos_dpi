import os
import sys
import subprocess
import tkinter as tk
from tkinter import filedialog
from PIL import Image

# ==================== 库检查和自动安装 ====================
required_libs = {
    'PIL': 'Pillow',
    'win32com': 'pywin32'
}


def check_and_install_libs():
    missing_libs = []
    for module, package in required_libs.items():
        try:
            if module == 'win32com':
                __import__('win32com.client')
            else:
                __import__(module)
        except ImportError:
            missing_libs.append(package)

    if missing_libs:
        print("检测到缺少以下库：", missing_libs)
        print("正在使用清华镜像源安装...")
        for lib in missing_libs:
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", "-i",
                                       "https://pypi.tuna.tsinghua.edu.cn/simple", lib])
                print(f"成功安装 {lib}")
            except subprocess.CalledProcessError as e:
                print(f"安装 {lib} 失败: {e}")
                print(f"请手动运行: pip install -i https://pypi.tuna.tsinghua.edu.cn/simple {lib}")
                sys.exit(1)
        print("所有库安装完成，请重新运行程序")
        sys.exit(0)


check_and_install_libs()

from PIL import Image
import win32com.client
import pythoncom
import time


# ==================== 辅助函数 ====================
def open_file_dialog(title="请选择文件", filetypes=[("所有文件", "*.*")]):
    """打开文件选择对话框"""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    file_selected = filedialog.askopenfilename(title=title, filetypes=filetypes)
    root.destroy()
    return file_selected


def open_folder_dialog(title="请选择文件夹"):
    """打开文件夹选择对话框"""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    folder_selected = filedialog.askdirectory(title=title)
    root.destroy()
    return folder_selected


def get_image_files(folder_path):
    """获取文件夹中所有jpg和png图片"""
    supported_formats = ('.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff')
    images = []
    for file in os.listdir(folder_path):
        if file.lower().endswith(supported_formats):
            images.append(file)
    return images


def convert_image_format(input_path, output_path, target_format, dpi=None):
    """转换图片格式和DPI"""
    try:
        img = Image.open(input_path)

        # 转换颜色模式
        if target_format == 'JPEG' and img.mode == 'RGBA':
            rgb_img = Image.new('RGB', img.size, (255, 255, 255))
            rgb_img.paste(img, mask=img.split()[3])
            img = rgb_img
        elif target_format == 'PNG' and img.mode not in ('RGBA', 'RGB', 'L'):
            img = img.convert('RGB')

        if dpi:
            img.save(output_path, format=target_format, dpi=(dpi, dpi))
        else:
            img.save(output_path, format=target_format)
        return True
    except Exception as e:
        print(f"转换失败 {input_path}: {e}")
        return False


def select_paths():
    """选择输入输出路径"""
    print("\n请选择输入文件夹...")
    input_path = open_folder_dialog("请选择输入文件夹")
    if not input_path:
        print("未选择输入文件夹，操作取消")
        return None, None
    print(f"已选择输入路径: {input_path}")

    print("\n请选择输出文件夹...")
    output_path = open_folder_dialog("请选择输出文件夹")
    if not output_path:
        print("未选择输出文件夹，操作取消")
        return None, None
    print(f"已选择输出路径: {output_path}")

    return input_path, output_path


def get_naming_mode():
    """获取命名模式选择"""
    print("\n请设置图像名称：")
    print("--1.按照原始名称保存")
    print("--2.自定义图像名称")
    print("--3.批量设置图像名称")
    choice = input("请输入选项（1/2/3）：").strip()
    return choice


def generate_output_names(filenames, naming_mode):
    """根据命名模式生成输出文件名"""
    if naming_mode == "1":
        return [os.path.splitext(f)[0] for f in filenames]

    elif naming_mode == "2":
        print("\n--- 自定义图像名称 ---")
        new_names = []
        for old_name in filenames:
            old_base = os.path.splitext(old_name)[0]
            new_name = input(f"请输入 '{old_base}' 的新名称（不含后缀）：").strip()
            if not new_name:
                new_name = old_base
            new_names.append(new_name)
        return new_names

    elif naming_mode == "3":
        base_name = input("请输入批量名称前缀：").strip()
        if not base_name:
            base_name = "image"
        return [f"{base_name}{'' if i == 0 else f'({i})'}" for i in range(len(filenames))]

    else:
        print("无效选项，将使用原始名称保存")
        return [os.path.splitext(f)[0] for f in filenames]


def perform_conversion(input_path, output_path, target_format, dpi=None):
    """执行图片转换"""
    images = get_image_files(input_path)
    if not images:
        print("输入文件夹中没有找到jpg或png图片")
        return

    naming_mode = get_naming_mode()
    output_names = generate_output_names(images, naming_mode)

    ext = '.jpg' if target_format == 'JPEG' else '.png'

    success_count = 0
    for i, img_file in enumerate(images):
        input_full = os.path.join(input_path, img_file)
        output_filename = output_names[i] + ext
        output_full = os.path.join(output_path, output_filename)

        if convert_image_format(input_full, output_full, target_format, dpi):
            success_count += 1
            dpi_msg = f" (DPI: {dpi})" if dpi else ""
            print(f"✓ 已转换: {img_file} -> {output_filename}{dpi_msg}")
        else:
            print(f"✗ 转换失败: {img_file}")

    print(f"\n转换完成！成功: {success_count}/{len(images)}")


def set_dpi():
    """设置图片DPI功能"""
    print("\n--- 图片DPI设置 ---")
    print("支持常用DPI：72, 96, 150, 200, 300, 600")

    dpi_input = input("请输入目标DPI值：").strip()
    try:
        dpi = int(dpi_input)
        valid_dpi = [72, 96, 150, 200, 300, 600]
        if dpi not in valid_dpi:
            print(f"警告：{dpi}不在推荐列表中，将使用您输入的值")
    except ValueError:
        print("输入的DPI无效，将使用默认值96")
        dpi = 96

    input_path, output_path = select_paths()
    if not input_path or not output_path:
        return

    images = get_image_files(input_path)
    if not images:
        print("输入文件夹中没有找到jpg或png图片")
        return

    naming_mode = get_naming_mode()
    output_names = generate_output_names(images, naming_mode)

    success_count = 0
    for i, img_file in enumerate(images):
        input_full = os.path.join(input_path, img_file)
        ext = os.path.splitext(img_file)[1]
        output_filename = output_names[i] + ext
        output_full = os.path.join(output_path, output_filename)

        img = Image.open(input_full)
        original_format = img.format

        if convert_image_format(input_full, output_full, original_format, dpi):
            success_count += 1
            print(f"✓ 已设置DPI: {img_file} -> {output_filename} (DPI: {dpi})")
        else:
            print(f"✗ 处理失败: {img_file}")

    print(f"\nDPI设置完成！成功: {success_count}/{len(images)}")


# ==================== DPI检查功能 ====================
def check_image_dpi():
    """检查图片的DPI信息"""
    print("\n--- 检查图片DPI ---")
    print("请选择要检查的方式：")
    print("--1. 检查单个图片文件")
    print("--2. 检查文件夹中所有图片")

    choice = input("请输入选项（1/2）：").strip()

    if choice == "1":
        # 检查单个文件
        print("\n请选择图片文件...")
        image_file = open_file_dialog("请选择图片文件",
                                      [("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif *.tiff"), ("所有文件", "*.*")])
        if not image_file:
            print("未选择文件，操作取消")
            return

        print(f"\n文件: {os.path.basename(image_file)}")
        print("-" * 60)
        check_single_image_dpi(image_file)

    elif choice == "2":
        # 检查文件夹中所有图片
        print("\n请选择包含图片的文件夹...")
        folder_path = open_folder_dialog("请选择图片文件夹")
        if not folder_path:
            print("未选择文件夹，操作取消")
            return

        print(f"\n文件夹: {folder_path}")
        print("-" * 60)
        check_folder_images_dpi(folder_path)

    else:
        print("无效选项")


def check_single_image_dpi(image_path):
    """检查单张图片的DPI"""
    try:
        with Image.open(image_path) as img:
            # 获取图片信息
            format_name = img.format
            size = img.size
            mode = img.mode

            # 获取DPI信息
            dpi_info = img.info.get('dpi', None)

            print(f"文件名: {os.path.basename(image_path)}")
            print(f"格式: {format_name}")
            print(f"尺寸: {size[0]} x {size[1]} 像素")
            print(f"色彩模式: {mode}")

            if dpi_info and len(dpi_info) >= 2:
                print(f"DPI: {dpi_info[0]} x {dpi_info[1]}")
                # 判断DPI是否标准
                if dpi_info[0] == dpi_info[1]:
                    if dpi_info[0] in [72, 96, 150, 200, 300, 600]:
                        print(f"状态: ✓ 标准DPI ({dpi_info[0]})")
                    else:
                        print(f"状态: ⚠ 非标准DPI ({dpi_info[0]})，建议使用72/96/150/200/300/600")
                else:
                    print(f"状态: ⚠ 水平/垂直DPI不一致")
            else:
                print("DPI: 未设置 (使用默认值，通常为72或96)")
                print("状态: ⚠ 图片未包含DPI信息")

            # 计算实际打印尺寸
            if dpi_info and dpi_info[0] > 0:
                width_inch = size[0] / dpi_info[0]
                height_inch = size[1] / dpi_info[1] if len(dpi_info) > 1 else size[1] / dpi_info[0]
                print(f"打印尺寸: {width_inch:.2f} x {height_inch:.2f} 英寸")
                print(f"          {width_inch * 2.54:.2f} x {height_inch * 2.54:.2f} 厘米")

    except Exception as e:
        print(f"读取图片失败: {e}")


def check_folder_images_dpi(folder_path):
    """检查文件夹中所有图片的DPI"""
    images = get_image_files(folder_path)

    if not images:
        print("未找到支持的图片文件")
        return

    print(f"找到 {len(images)} 个图片文件\n")

    # 统计信息
    stats = {
        'total': len(images),
        'with_dpi': 0,
        'without_dpi': 0,
        'standard_dpi': {72: 0, 96: 0, 150: 0, 200: 0, 300: 0, 600: 0},
        'non_standard': 0
    }

    print("详细列表：")
    print("-" * 80)

    for i, img_file in enumerate(images, 1):
        img_path = os.path.join(folder_path, img_file)
        try:
            with Image.open(img_path) as img:
                dpi_info = img.info.get('dpi', None)

                if dpi_info and len(dpi_info) >= 2:
                    stats['with_dpi'] += 1
                    dpi_value = int(dpi_info[0])

                    if dpi_value in stats['standard_dpi']:
                        stats['standard_dpi'][dpi_value] += 1
                        status = f"标准DPI ({dpi_value})"
                    else:
                        stats['non_standard'] += 1
                        status = f"非标准DPI ({dpi_value})"

                    print(
                        f"{i:3d}. {img_file:30s} | DPI: {dpi_value:3d} | 尺寸: {img.size[0]}x{img.size[1]} | {status}")
                else:
                    stats['without_dpi'] += 1
                    print(f"{i:3d}. {img_file:30s} | DPI: 未设置 | 尺寸: {img.size[0]}x{img.size[1]} | ⚠ 缺少DPI信息")

        except Exception as e:
            print(f"{i:3d}. {img_file:30s} | 错误: {e}")

    # 显示统计信息
    print("\n" + "=" * 80)
    print("统计信息：")
    print(f"总文件数: {stats['total']}")
    print(f"包含DPI信息: {stats['with_dpi']} ({stats['with_dpi'] / stats['total'] * 100:.1f}%)")
    print(f"缺少DPI信息: {stats['without_dpi']} ({stats['without_dpi'] / stats['total'] * 100:.1f}%)")

    if stats['with_dpi'] > 0:
        print("\nDPI分布情况：")
        for dpi, count in stats['standard_dpi'].items():
            if count > 0:
                print(f"  {dpi} DPI: {count} 张 ({count / stats['with_dpi'] * 100:.1f}%)")
        if stats['non_standard'] > 0:
            print(f"  其他DPI: {stats['non_standard']} 张 ({stats['non_standard'] / stats['with_dpi'] * 100:.1f}%)")

    print("\n建议：")
    if stats['without_dpi'] > 0:
        print("• 缺少DPI信息的图片可以使用功能3设置标准DPI")
    if stats['non_standard'] > 0:
        print("• 存在非标准DPI的图片，建议统一调整为标准DPI（72/96/150/200/300/600）")
    if stats['with_dpi'] > 0:
        standard_count = sum(stats['standard_dpi'].values())
        if standard_count < stats['with_dpi']:
            print("• 建议将图片DPI统一为标准值，便于批量处理和打印")


# ==================== PPT转图片功能（使用win32com） ====================
def check_ppt_support():
    """检查是否支持PPT导出功能"""
    try:
        import win32com.client
        import pythoncom
        return True
    except ImportError:
        print("\n警告：PPT导出功能需要安装 pywin32 库")
        print("请运行以下命令安装：")
        print("pip install -i https://pypi.tuna.tsinghua.edu.cn/simple pywin32")
        return False


def normalize_path(path):
    """将路径中的正斜杠转换为反斜杠"""
    return path.replace('/', '\\')


def ppt_to_images():
    """将PPT幻灯片导出为图片（使用win32com）"""
    print("\n--- PPT幻灯片导出为图片 ---")

    if not check_ppt_support():
        input("按回车键返回主菜单...")
        return

    # 选择PPT文件
    print("\n请选择PPT文件...")
    ppt_file = open_file_dialog("请选择PPT文件", [("PowerPoint文件", "*.pptx *.ppt"), ("所有文件", "*.*")])
    if not ppt_file:
        print("未选择PPT文件，操作取消")
        return

    print(f"已选择PPT文件: {ppt_file}")

    # 选择输出文件夹
    print("\n请选择输出文件夹...")
    output_path = open_folder_dialog("请选择输出文件夹")
    if not output_path:
        print("未选择输出文件夹，操作取消")
        return

    print(f"已选择输出路径: {output_path}")

    # 选择输出格式
    print("\n请选择导出图片格式：")
    print("--1. PNG格式")
    print("--2. JPG格式")
    format_choice = input("请输入选项（1/2）：").strip()

    if format_choice == "1":
        img_format = "PNG"
        ext = ".png"
    elif format_choice == "2":
        img_format = "JPG"
        ext = ".jpg"
    else:
        print("无效选项，将使用PNG格式")
        img_format = "PNG"
        ext = ".png"

    # 选择DPI
    print("\n请选择导出DPI：")
    print("支持常用DPI：72, 96, 150, 200, 300, 600")
    dpi_input = input("请输入目标DPI值（默认96）：").strip()

    if dpi_input:
        try:
            dpi = int(dpi_input)
            valid_dpi = [72, 96, 150, 200, 300, 600]
            if dpi not in valid_dpi:
                print(f"警告：{dpi}不在推荐列表中，将使用您输入的值")
        except ValueError:
            print("输入的DPI无效，将使用默认值96")
            dpi = 96
    else:
        dpi = 96

    # 根据DPI计算图片尺寸（标准尺寸1920x1080基于96DPI）
    base_width = 1920
    base_height = 1080
    scale_factor = dpi / 96
    width = int(base_width * scale_factor)
    height = int(base_height * scale_factor)

    # 选择命名方式
    print("\n请选择幻灯片命名方式：")
    print("--1. 幻灯片1, 幻灯片2, 幻灯片3...")
    print("--2. 自定义前缀")
    naming_choice = input("请输入选项（1/2）：").strip()

    if naming_choice == "2":
        prefix = input("请输入自定义前缀：").strip()
        if not prefix:
            prefix = "slide"
    else:
        prefix = "幻灯片"

    # 导出PPT幻灯片
    powerpoint = None
    presentation = None

    try:
        pythoncom.CoInitialize()

        # 创建PowerPoint应用程序对象
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        # 设置为可见但最小化
        powerpoint.Visible = True
        powerpoint.WindowState = 2  # 2 = Minimized（最小化）

        # 打开PPT文件
        print("正在打开PPT文件...")
        presentation = powerpoint.Presentations.Open(ppt_file)

        # 获取幻灯片总数
        slide_count = presentation.Slides.Count
        print(f"\n开始导出 {slide_count} 张幻灯片...")

        # 逐张导出
        for i, slide in enumerate(presentation.Slides, start=1):
            # 构建输出文件名
            if naming_choice == "1":
                filename = f"{prefix}{i}{ext}"
            else:
                if i == 1:
                    filename = f"{prefix}{ext}"
                else:
                    filename = f"{prefix}({i - 1}){ext}"

            output_file = os.path.join(output_path, filename)
            # 将路径中的正斜杠转换为反斜杠，解决PowerPoint无法保存的问题
            output_file = normalize_path(output_file)

            # 导出图片
            slide.Export(output_file, img_format, width, height)
            print(f"✓ 已导出: 第{i}张幻灯片 -> {filename}")

        print(f"\nPPT导出完成！共导出 {slide_count} 张图片到: {output_path}")
        print(f"导出参数：格式={img_format}, DPI={dpi}, 尺寸={width}x{height}")

    except Exception as e:
        print(f"导出失败: {e}")
        print("\n可能的解决方法：")
        print("1. 确保已安装Microsoft PowerPoint")
        print("2. 确保PPT文件未被其他程序打开")
        print("3. 检查输出路径是否有写入权限")
        print("4. 尝试以管理员身份运行此程序")
        print("5. 检查PPT文件是否损坏或需要密码")
    finally:
        # 关闭资源
        try:
            if presentation:
                presentation.Close()
        except:
            pass

        try:
            if powerpoint:
                powerpoint.Quit()
        except:
            pass

        pythoncom.CoUninitialize()
        print("\n提示：PowerPoint窗口将自动关闭，如果没有请手动关闭")


def batch_convert_ppt():
    """批量转换PPT文件（使用win32com）"""
    print("\n--- 批量PPT转图片 ---")

    if not check_ppt_support():
        input("按回车键返回主菜单...")
        return

    # 选择包含PPT文件的文件夹
    print("\n请选择包含PPT文件的文件夹...")
    input_folder = open_folder_dialog("请选择包含PPT文件的文件夹")
    if not input_folder:
        print("未选择文件夹，操作取消")
        return

    # 查找所有PPT文件
    ppt_files = []
    for file in os.listdir(input_folder):
        if file.lower().endswith(('.ppt', '.pptx')):
            ppt_files.append(os.path.join(input_folder, file))

    if not ppt_files:
        print("未找到PPT文件")
        return

    print(f"找到 {len(ppt_files)} 个PPT文件")

    # 选择输出文件夹
    print("\n请选择输出文件夹...")
    output_base = open_folder_dialog("请选择输出文件夹")
    if not output_base:
        print("未选择输出文件夹，操作取消")
        return

    # 选择输出格式
    print("\n请选择导出图片格式：")
    print("--1. PNG格式")
    print("--2. JPG格式")
    format_choice = input("请输入选项（1/2）：").strip()

    if format_choice == "1":
        img_format = "PNG"
        ext = ".png"
    else:
        img_format = "JPG"
        ext = ".jpg"

    # 选择DPI
    print("\n请选择导出DPI：")
    dpi_input = input("请输入目标DPI值（默认96）：").strip()
    dpi = int(dpi_input) if dpi_input else 96

    # 根据DPI计算图片尺寸
    base_width = 1920
    base_height = 1080
    scale_factor = dpi / 96
    width = int(base_width * scale_factor)
    height = int(base_height * scale_factor)

    # 选择命名方式
    print("\n请选择命名方式：")
    print("--1. 按幻灯片编号（slide1, slide2...）")
    print("--2. 自定义前缀")
    naming_choice = input("请输入选项（1/2）：").strip()

    if naming_choice == "2":
        custom_prefix = input("请输入自定义前缀：").strip()
        if not custom_prefix:
            custom_prefix = "slide"
    else:
        custom_prefix = "slide"

    # 处理每个PPT
    total_slides = 0
    success_ppts = 0

    for ppt_file in ppt_files:
        ppt_name = os.path.splitext(os.path.basename(ppt_file))[0]
        output_path = os.path.join(output_base, ppt_name)

        # 为每个PPT创建子文件夹
        if not os.path.exists(output_path):
            os.makedirs(output_path)

        powerpoint = None
        presentation = None

        try:
            pythoncom.CoInitialize()
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            powerpoint.Visible = True
            powerpoint.WindowState = 2  # 最小化

            presentation = powerpoint.Presentations.Open(ppt_file)
            slide_count = presentation.Slides.Count
            total_slides += slide_count

            print(f"\n处理: {ppt_name} ({slide_count}张幻灯片)")

            for i, slide in enumerate(presentation.Slides, start=1):
                if naming_choice == "1":
                    filename = f"{custom_prefix}{i}{ext}"
                else:
                    if i == 1:
                        filename = f"{custom_prefix}{ext}"
                    else:
                        filename = f"{custom_prefix}({i - 1}){ext}"

                output_file = os.path.join(output_path, filename)
                # 将路径中的正斜杠转换为反斜杠
                output_file = normalize_path(output_file)

                slide.Export(output_file, img_format, width, height)

            presentation.Close()
            success_ppts += 1
            print(f"✓ 完成: {ppt_name}")

        except Exception as e:
            print(f"✗ 处理失败 {ppt_name}: {e}")
        finally:
            try:
                if presentation:
                    presentation.Close()
            except:
                pass
            try:
                if powerpoint:
                    powerpoint.Quit()
            except:
                pass
            pythoncom.CoUninitialize()

    print(f"\n批量转换完成！共处理 {success_ppts}/{len(ppt_files)} 个PPT文件，导出 {total_slides} 张图片")
    print(f"导出参数：格式={img_format}, DPI={dpi}, 尺寸={width}x{height}")


# ==================== 显示系统状态和提示 ====================
def show_system_status():
    """显示系统状态和提示信息"""
    print("\n" + "=" * 60)
    print("系统状态和提示")
    print("=" * 60)

    # 检查PPT支持
    try:
        import win32com.client
        ppt_supported = "✓ 可用"
    except ImportError:
        ppt_supported = "✗ 不可用（缺少pywin32）"

    print(f"PPT导出功能: {ppt_supported}")
    print(f"图片转换功能: ✓ 可用")
    print(f"DPI检查功能: ✓ 可用")
    print(f"Python版本: {sys.version.split()[0]}")

    print("\n提示信息：")
    print("• PPT导出功能需要安装 Microsoft PowerPoint")
    print("• 导出过程中PowerPoint窗口会最小化运行")
    print("• 导出的图片DPI可以自由设置（72/96/150/200/300/600）")
    print("• 图片命名支持原始名称、自定义和批量三种方式")
    print("• 新增DPI检查功能，可查看图片的DPI信息")
    print("=" * 60)


# ==================== 主菜单 ====================
def main_menu():
    while True:
        # 显示系统状态和提示（放在菜单上面）
        show_system_status()

        print("\n" + "=" * 50)
        print("图片转换工具 - 主菜单")
        print("=" * 50)
        print("--1. jpg格式转换png格式")
        print("--2. png格式转换jpg格式")
        print("--3. 图片dpi设置")
        print("--4. 检查图片dpi")
        print("--5. PPT转图片（单文件）")
        print("--6. PPT转图片（批量转换）")
        print("--7. 退出程序")
        print("=" * 50)

        choice = input("请选择所需功能（1-7）：").strip()

        if choice == "1":
            print("\n--- jpg转png ---")
            input_path, output_path = select_paths()
            if input_path and output_path:
                perform_conversion(input_path, output_path, 'PNG')

        elif choice == "2":
            print("\n--- png转jpg ---")
            input_path, output_path = select_paths()
            if input_path and output_path:
                perform_conversion(input_path, output_path, 'JPEG')

        elif choice == "3":
            set_dpi()

        elif choice == "4":
            check_image_dpi()

        elif choice == "5":
            ppt_to_images()

        elif choice == "6":
            batch_convert_ppt()

        elif choice == "7":
            print("感谢使用，再见！")
            break

        else:
            print("无效选项，请重新输入")

        # 等待用户按键继续
        input("\n按回车键继续...")


# ==================== 程序入口 ====================
if __name__ == "__main__":
    print("正在启动图片转换工具...")
    print("新增功能：检查图片DPI信息")
    main_menu()