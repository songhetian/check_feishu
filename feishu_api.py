import json
import time

class FeishuAPI:
    def __init__(self, app_id, app_secret):
        import lark_oapi as lark
        self.client = (
            lark.Client.builder()
            .app_id(app_id)
            .app_secret(app_secret)
            .log_level(lark.LogLevel.INFO)
            .build()
        )

    def get_all_messages(self, container_id, container_id_type="chat", page_size=50, 
                         start_time=None, end_time=None, log_func=None, filter_keywords=None, is_regex=False):
        from lark_oapi.api.im.v1 import ListMessageRequest
        import re
        messages = []
        page_token = None
        has_more = True
        page_count = 0
        total_fetched = 0

        regex_patterns = []
        if is_regex and filter_keywords:
            for kw in filter_keywords:
                try: regex_patterns.append(re.compile(kw))
                except: continue

        while has_more:
            page_count += 1
            if log_func: log_func(f"正在同步第 {page_count} 页数据...")

            builder = ListMessageRequest.builder() \
                .container_id_type(container_id_type) \
                .container_id(container_id) \
                .page_size(page_size)
            
            if start_time: builder.start_time(str(start_time))
            if end_time: builder.end_time(str(end_time))
            if page_token: builder.page_token(page_token)

            request = builder.build()
            response = self.client.im.v1.message.list(request)

            if not response.success():
                raise Exception(f"飞书通讯失败: {response.msg}")

            data = response.data
            if not data or not data.items: break

            for item in data.items:
                total_fetched += 1
                if item.msg_type == "text":
                    try:
                        content_json = json.loads(item.body.content)
                        text = content_json.get("text", "").strip() # 去除消息首尾空格
                        if not text: continue
                        
                        if filter_keywords:
                            if is_regex:
                                # 正则模式：保持原有的正则搜索（包含逻辑，除非用户用了 ^$）
                                if any(p.search(text) for p in regex_patterns):
                                    messages.append(text)
                            else:
                                # 普词模式：改为精确匹配（必须完全相等）
                                if any(kw.strip() == text for kw in filter_keywords):
                                    messages.append(text)
                        else:
                            messages.append(text)
                    except: continue

            has_more = data.has_more
            page_token = data.page_token
            if log_func: log_func(f"已扫描 {total_fetched} 条，命中有效记录 {len(messages)} 条")
            if has_more: time.sleep(0.05)

        return messages
