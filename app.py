import requests
import json
import base64
from typing import Dict, Any

def module(arg):
    """
    工具的主入口函数，Coze平台会自动调用。
    """
    tool_name = arg._input.get("_tool_name")
    logger = arg._logger
    logger.info(f"正在执行工具: {tool_name}")

    # -------！！！核心修改区域！！！-------
    # 将下面引号里的内容，替换成你从Vercel获得的真实地址
    # 例如： BASE_URL = "https://word-template-plugin.vercel.app"
    BASE_URL = "https://your-vercel-app.vercel.app"  # <--- 必须修改！
    # ------------------------------------

    if tool_name == "write_doc":
        return write_document(arg._input, BASE_URL, logger) # 这里调用下面定义的函数
    else:
        return {"error": f"未知的工具名: {tool_name}"}

def write_document(input_data: Dict[str, Any], base_url: str, logger) -> Dict[str, Any]:
    """
    核心处理函数：接收模板URL和JSON字符串，生成文档。
    """
    # 1. 获取输入参数
    template_file_input = input_data.get("template_file", "")
    placeholder_data_str = input_data.get("placeholder_data", "{}")

    if not template_file_input:
        return {"error": "缺少必要参数：template_file（模板文件URL）"}
    
    logger.info("开始处理文档生成请求")

    try:
        # 2. 解析占位符数据 (JSON字符串 -> 字典)
        try:
            placeholder_data = json.loads(placeholder_data_str)
        except json.JSONDecodeError as e:
            return {"error": f"参数 placeholder_data 必须是有效的JSON字符串。错误: {str(e)}"}

        # 3. 获取模板文件内容（从Coze提供的URL下载）
        file_content = None
        if template_file_input.startswith(('http://', 'https://')):
            logger.info(f"从URL获取模板文件...")
            try:
                file_response = requests.get(template_file_input, timeout=30)
                file_response.raise_for_status()  # 检查HTTP错误
                file_content = file_response.content
            except requests.exceptions.RequestException as e:
                return {"error": f"下载模板文件失败: {str(e)}"}
        else:
            # 如果不是URL，可能是其他格式，这里简单处理为错误
            return {"error": "template_file 参数应为有效的文件URL"}

        # 4. 调用你的Vercel后端服务
        # 4.1 首先分析模板（获取file_id）
        files = {'file': ('template.docx', file_content)}
        analyze_response = requests.post(f"{base_url}/analyze-template", files=files, timeout=30)
        
        if analyze_response.status_code != 200:
            # 如果分析失败，尝试直接生成（依赖你的后端容错）
            file_id = "direct_generate"
            logger.warning("模板分析接口响应非200，尝试直接生成")
        else:
            analyze_data = analyze_response.json()
            if analyze_data.get('success'):
                file_id = analyze_data.get('file_id')
            else:
                file_id = "direct_generate"

        # 4.2 生成最终文档
        logger.info(f"正在生成文档，文件ID: {file_id}")
        payload = {
            "file_id": file_id,
            "filename": "template.docx",
            "data": placeholder_data
        }
        
        headers = {'Content-Type': 'application/json'}
        generate_response = requests.post(
            f"{base_url}/generate-document",
            data=json.dumps(payload, ensure_ascii=False),
            headers=headers,
            timeout=60
        )
        generate_data = generate_response.json()

        # 5. 处理生成结果
        if generate_response.status_code == 200 and generate_data.get('success'):
            download_url = generate_data.get('download_url', '')
            # 拼接完整的下载URL（如果返回的是相对路径）
            if download_url.startswith('/'):
                full_download_url = f"{base_url}{download_url}"
            else:
                full_download_url = download_url
            
            return {
                "success": True,
                "download_url": full_download_url,
                "filename": generate_data.get('filename', '生成的文档.docx'),
                "message": "文档生成成功！"
            }
        else:
            error_msg = generate_data.get('error', f'HTTP状态码: {generate_response.status_code}')
            return {"error": f"后端生成文档失败: {error_msg}"}

    except requests.exceptions.Timeout:
        return {"error": "请求处理服务超时，请稍后重试"}
    except requests.exceptions.ConnectionError:
        return {"error": f"无法连接到文档处理服务: {base_url}，请检查地址是否正确，且服务已启动"}
    except Exception as e:
        logger.error(f"处理过程中发生未预期错误: {str(e)}")
        return {"error": f"内部处理错误: {str(e)}"}