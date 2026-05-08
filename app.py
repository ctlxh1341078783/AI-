"""AI 用户需求发现系统 — 多步骤分析 + 统计图表 + Excel导出"""
import io, json, os, re, socket, subprocess, sys, threading, time, webbrowser
from collections import Counter
from pathlib import Path
import httpx
from flask import Flask, render_template_string, request, jsonify, send_file

app = Flask(__name__)
# PyInstaller 打包后的路径兼容
if getattr(sys, 'frozen', False):
    ROOT = Path(sys._MEIPASS)
else:
    ROOT = Path(__file__).parent
HTML_PATH = ROOT / "templates" / "index.html"

_cache = {"videos": [], "comments": [], "related_searches": [], "loaded": False, "results": {}}
_config = {"base_url": "https://api.deepseek.com/v1", "api_key": "", "model": "deepseek-v4-pro"}

# 代理检测缓存
_proxy_cache = {"url": "__init__", "ts": 0}


# ── 工具函数 ───────────────────────────────────────────

def _get_proxy():
    """检测代理，跨平台兼容。优先：环境变量 > 系统设置(Win/Mac) > 端口探测。缓存30秒"""
    now = time.time()
    if _proxy_cache["url"] != "__init__" and now - _proxy_cache["ts"] < 30:
        return _proxy_cache["url"]

    _proxy_cache["ts"] = now

    def _check_url(u):
        """验证代理地址格式，返回 http://host:port 或 None"""
        if u and ":" in u:
            u = u.strip()
            if not u.startswith("http"):
                u = "http://" + u
            return u
        return None

    # 1) 环境变量 (所有平台)
    for env_key in ["HTTPS_PROXY", "HTTP_PROXY", "ALL_PROXY", "https_proxy", "http_proxy", "all_proxy"]:
        val = os.environ.get(env_key, "")
        if val:
            addr = _check_url(val)
            if addr:
                _proxy_cache["url"] = addr
                return addr

    # 2) Windows 系统代理
    if sys.platform == "win32":
        try:
            import winreg
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Internet Settings")
            proxy_enable, _ = winreg.QueryValueEx(key, "ProxyEnable")
            if proxy_enable:
                proxy_server, _ = winreg.QueryValueEx(key, "ProxyServer")
                winreg.CloseKey(key)
                if proxy_server:
                    addr = proxy_server.split(";")[0].split("=")[-1].strip()
                    if addr and ":" in addr:
                        _proxy_cache["url"] = f"http://{addr}"
                        return _proxy_cache["url"]
            else:
                winreg.CloseKey(key)
        except Exception:
            pass

    # 3) macOS 系统代理 (scutil)
    if sys.platform == "darwin":
        try:
            out = subprocess.run(
                ["scutil", "--proxy"],
                capture_output=True, text=True, timeout=3
            )
            http_host, http_port, https_host, https_port = None, None, None, None
            for line in out.stdout.splitlines():
                line = line.strip()
                if "HTTPEnable" in line and "1" in line:
                    pass
                elif "HTTPProxy" in line and ":" in line:
                    http_host = line.split(":")[-1].strip()
                elif "HTTPPort" in line and ":" in line:
                    http_port = line.split(":")[-1].strip()
                elif "HTTPSProxy" in line and ":" in line:
                    https_host = line.split(":")[-1].strip()
                elif "HTTPSPort" in line and ":" in line:
                    https_port = line.split(":")[-1].strip()
            # 优先用 HTTPS，其次 HTTP
            if https_host and https_port:
                addr = f"http://{https_host}:{https_port}"
                _proxy_cache["url"] = addr
                return addr
            if http_host and http_port:
                addr = f"http://{http_host}:{http_port}"
                _proxy_cache["url"] = addr
                return addr
        except Exception:
            pass

    # 4) 探测常见本地代理端口 (Clash 7890/7891, v2ray 10808/10809, SS 1080)
    common_ports = [7890, 7891, 10808, 10809, 1080, 8080, 8888]
    for host in ["127.0.0.1", "localhost"]:
        for port in common_ports:
            try:
                s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                s.settimeout(0.5)
                if s.connect_ex((host, port)) == 0:
                    s.close()
                    _proxy_cache["url"] = f"http://{host}:{port}"
                    return _proxy_cache["url"]
                s.close()
            except Exception:
                continue

    _proxy_cache["url"] = None
    return None


def _make_client(timeout=180):
    proxy = _get_proxy()
    return httpx.Client(proxy=proxy, timeout=timeout)


def _call_ai(messages: list, max_tokens=4000, timeout=180) -> str:
    proxy = _get_proxy()
    last_error = None
    t = httpx.Timeout(30.0, read=float(timeout), write=30.0, pool=5.0)

    # 依次尝试：代理 → 直连(verify) → 直连(不验证, 兜底 SSL 错误)
    attempts = []
    if proxy:
        attempts.append((proxy, True, f"代理 {proxy}"))
    attempts.append((None, True, "直连"))
    attempts.append((None, False, "直连(不验证SSL)"))

    for idx, (use_proxy, verify, label) in enumerate(attempts):
        is_last = (idx == len(attempts) - 1)
        print(f"[AI] 尝试 {label}，超时 read={t.read}s ...")
        client = httpx.Client(proxy=use_proxy, timeout=t, verify=verify)
        try:
            r = client.post(
                f"{_config['base_url'].rstrip('/')}/chat/completions",
                headers={"Authorization": f"Bearer {_config['api_key']}", "Content-Type": "application/json"},
                json={"model": _config["model"], "messages": messages, "temperature": 0.3, "max_tokens": max_tokens},
            )
            r.raise_for_status()
            result = r.json()["choices"][0]["message"]["content"].strip()
            print(f"[AI] {label} 成功，返回 {len(result)} 字符")
            return result
        except Exception as e:
            last_error = e
            print(f"[AI] {label} 失败: {e}")
            if is_last:
                raise last_error
            # 仅 SSL 错误才值得尝试 verify=False；代理失败可尝试直连
            is_ssl_err = "ssl" in str(e).lower() or "certificate" in str(e).lower()
            if not is_ssl_err and use_proxy is None:
                raise last_error
        finally:
            client.close()

    raise last_error


def _extract_json(text: str):
    """从AI回复中提取JSON，支持多种格式和容错"""
    # 1) ```json ... ``` 代码块
    m = re.search(r'```json\s*([\s\S]*?)\s*```', text)
    if m:
        try:
            return json.loads(m.group(1))
        except json.JSONDecodeError:
            pass
    # 2) 直接 JSON
    text_stripped = text.strip()
    if text_stripped.startswith('[') or text_stripped.startswith('{'):
        try:
            return json.loads(text_stripped)
        except json.JSONDecodeError:
            pass
    # 3) 尝试修复常见问题: 末尾多余逗号、未闭合括号
    try:
        fixed = re.sub(r',\s*}', '}', text_stripped)
        fixed = re.sub(r',\s*]', ']', fixed)
        return json.loads(fixed)
    except json.JSONDecodeError:
        pass
    # 4) 查找第一个 [ 或 { 到最后一个 ] 或 }
    m2 = re.search(r'(\[|\{)[\s\S]*(\]|\})', text)
    if m2:
        try:
            return json.loads(m2.group(0))
        except json.JSONDecodeError:
            pass
    raise ValueError(f"无法从AI回复中提取有效JSON。原始回复前500字: {text[:500]}")


def _top_comments(comments, n=200, max_chars=8000):
    """取点赞最高的评论，构建分析文本"""
    sorted_c = sorted(comments, key=lambda x: x.get("likes", 0), reverse=True)
    lines, chars = [], 0
    for i, c in enumerate(sorted_c[:n]):
        text = str(c.get("text", "") or "").replace("\n", " ")[:200]
        line = f"[{i+1}] [{c.get('likes',0)}赞] {c.get('user','')}: {text}"
        if chars + len(line) > max_chars: break
        lines.append(line); chars += len(line)
    return "\n".join(lines)


def _split_topics(raw):
    """拆分话题字符串：支持 # 和 ; 两种分隔符"""
    # 先按 # 拆，再按 ; 拆
    items = []
    for part in str(raw).split("#"):
        for sub in part.split(";"):
            sub = sub.strip()
            if sub:
                items.append(sub)
    return items


def _clean_topic(t):
    """清洗话题名：去掉话题ID（半角/全角括号包裹的5位以上数字）"""
    t = t.strip()
    # 去掉 "#" 前缀
    t = t.lstrip('#')
    # 去掉所有括号包裹的数字ID: (12345678) 或 （12345678）
    t = re.sub(r'[\(（]\d{5,}[\)）]', '', t)
    # 去掉末尾紧跟的纯数字ID（10位以上，无括号的情况）
    t = re.sub(r'[\s_]*\d{10,}$', '', t)
    return t.strip()


def _safe_int(v, default=0):
    try: return int(v)
    except: return default


# ── 中文分词 (无 jieba 时的降级方案) ──────────────────

def _tokenize(text):
    """简单中文分词：提取2-4字词组 + 英文单词"""
    tokens = []
    # 英文单词
    for w in re.findall(r'[a-zA-Z]{2,}', text):
        tokens.append(w.lower())
    # 中文2-4字词组
    chinese = re.sub(r'[^一-鿿]', '', text)
    for n in [4, 3, 2]:
        for i in range(len(chinese) - n + 1):
            tokens.append(chinese[i:i+n])
    return tokens


# ── 页面 ───────────────────────────────────────────────

@app.route("/")
def index():
    return render_template_string(HTML_PATH.read_text(encoding="utf-8"))


# ── 连接测试 & 配置 ────────────────────────────────────

@app.route("/api/test-connection", methods=["POST"])
def test_connection():
    data = request.get_json()
    proxy = _get_proxy()
    reply = None
    last_error = None

    for use_proxy in ([proxy] if proxy else []) + [None]:
        client = httpx.Client(proxy=use_proxy, timeout=30)
        try:
            r = client.post(
                f"{data['base_url'].rstrip('/')}/chat/completions",
                headers={"Authorization": f"Bearer {data['api_key']}", "Content-Type": "application/json"},
                json={"model": data.get("model", "deepseek-v4-pro"), "messages": [{"role": "user", "content": "回复 OK"}], "max_tokens": 10},
            )
            r.raise_for_status()
            reply = r.json()["choices"][0]["message"]["content"].strip()
            client.close()
            break
        except Exception as e:
            last_error = e
            client.close()

    if reply is None:
        return jsonify({"ok": False, "error": str(last_error)})

    _config.update({"base_url": data["base_url"], "api_key": data["api_key"], "model": data.get("model", "deepseek-v4-pro")})
    return jsonify({"ok": True, "reply": reply})


# ── Step 0: 加载数据 + 基础统计 ────────────────────────

@app.route("/api/load-excel", methods=["POST"])
def load_excel():
    from openpyxl import load_workbook

    if 'file' not in request.files:
        return jsonify({"error": "请上传文件"})
    file = request.files['file']
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({"error": "仅支持 .xlsx / .xls"})

    file_data = file.read()
    wb = load_workbook(io.BytesIO(file_data), read_only=True)
    sheets = wb.sheetnames

    videos, comments, related_searches = [], [], []

    # ── 读取视频 ──
    if "视频" in sheets:
        ws = wb["视频"]
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        for row in ws.iter_rows(min_row=2, values_only=True):
            v = {k: (v if v is not None else "") for k, v in zip(headers, row)}
            videos.append(v)

    # ── 读取评论 ──
    if "评论" in sheets:
        ws = wb["评论"]
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        for row in ws.iter_rows(min_row=2, values_only=True):
            c = {k: (v if v is not None else "") for k, v in zip(headers, row)}
            if "评论内容" in c: c["text"] = str(c.pop("评论内容"))
            if "点赞数" in c:
                c["likes"] = _safe_int(c["点赞数"]); del c["点赞数"]
            if "用户昵称" in c: c["user"] = str(c.pop("用户昵称"))
            comments.append(c)

    if "相关搜索" in sheets:
        ws = wb["相关搜索"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]: related_searches.append(str(row[0]))

    wb.close()

    # ── 计算全量统计数据 ──

    topic_counter = Counter()
    topic_video_map = {}  # 话题 → 视频列表
    video_tags = Counter()
    tag_video_map = {}    # 标签 → 视频列表
    for v in videos:
        t = v.get("话题", "") or v.get("topics", "")
        if t:
            for topic in _split_topics(t):
                topic = _clean_topic(topic)
                if topic and len(topic) > 1:
                    topic_counter[topic] += 1
                    topic_video_map.setdefault(topic, []).append(v)
        tg = v.get("视频标签", "") or v.get("video_tags", "")
        if tg:
            # 支持逗号和分号两种分隔符
            items = []
            for part in str(tg).split(","):
                for sub in part.split(";"):
                    sub = sub.strip()
                    if sub:
                        items.append(sub)
            for tag in items:
                if len(tag) > 1:
                    video_tags[tag] += 1
                    tag_video_map.setdefault(tag, []).append(v)

    # 评论高频词
    all_text = " ".join(str(c.get("text", "")) for c in comments)
    word_counter = Counter()
    stopwords = {"就是","这个","那个","什么","没有","可以","不是","现在","已经","没有","还是","因为",
                 "所以","如果","虽然","但是","而且","然后","一个","一种","一些","一下","一定","不会",
                 "为什么","怎么","怎么样","怎么办","哪里","哪个","那种","这些","那些","他们","我们",
                 "就是","真的","觉得","知道","可能","应该","需要","已经","比较","非常","特别","目前",
                 "主要","其实","一般","基本","不过","当然","只是","比如","的话","或者","还有","其他",
                 "这样","那样","那么","这么","什么","怎么","多少","第","了","在","是","的","我","你",
                 "也","都","就","要","有","不","说","看","这","那","和","会","能","很","啊","吧","呢",
                 "吗","哦","嗯","哈","呀","哎","喔","啦","哟"}
    for word in _tokenize(all_text):
        if word not in stopwords and len(word) >= 2:
            word_counter[word] += 1

    # 评论点赞分布
    likes_list = sorted([c.get("likes", 0) for c in comments], reverse=True)
    likes_ranges = {"0赞": 0, "1-5赞": 0, "6-10赞": 0, "11-50赞": 0, "51-100赞": 0, "100赞以上": 0}
    for l in likes_list:
        if l == 0: likes_ranges["0赞"] += 1
        elif l <= 5: likes_ranges["1-5赞"] += 1
        elif l <= 10: likes_ranges["6-10赞"] += 1
        elif l <= 50: likes_ranges["11-50赞"] += 1
        elif l <= 100: likes_ranges["51-100赞"] += 1
        else: likes_ranges["100赞以上"] += 1

    # 视频各项数值
    video_likes = [_safe_int(v.get("点赞数", 0)) for v in videos]
    video_comments = [_safe_int(v.get("评论数", 0)) for v in videos]
    video_shares = [_safe_int(v.get("分享数", 0)) for v in videos]
    video_collects = [_safe_int(v.get("收藏数", 0)) for v in videos]

    # ── Top 排行 ──
    def _top_videos(key, n=10):
        """取某指标最高的N个视频"""
        sorted_v = sorted(videos, key=lambda x: _safe_int(x.get(key, 0)), reverse=True)
        return [{"desc": (v.get("描述", "") or v.get("desc", ""))[:60],
                 "author": v.get("作者昵称", "") or v.get("author_nickname", ""),
                 "likes": _safe_int(v.get("点赞数", 0)),
                 "comments": _safe_int(v.get("评论数", 0)),
                 "shares": _safe_int(v.get("分享数", 0)),
                 "collects": _safe_int(v.get("收藏数", 0)),
                 "value": _safe_int(v.get(key, 0)),
                 "topic": ",".join(_clean_topic(t) for t in _split_topics(v.get("话题", "") or v.get("topics", "")) if t.strip())[:60],
                } for v in sorted_v[:n]]

    def _top_comments_by_likes(n=20):
        sorted_c = sorted(comments, key=lambda x: x.get("likes", 0), reverse=True)
        return [{"text": c.get("text", "")[:120], "user": c.get("user", ""),
                 "likes": c.get("likes", 0), "reply_count": _safe_int(c.get("回复数", 0)),
                 "video_desc": (c.get("视频描述", "") or "")[:50]}
                for c in sorted_c[:n]]

    # 标签下视频的统计
    def _calc_topic_tag_stats(video_map, counter, top_n=20):
        stats = []
        for name, count in counter.most_common(top_n):
            vs = video_map.get(name, [])
            total_likes = sum(_safe_int(v.get("点赞数", 0)) for v in vs)
            total_comments = sum(_safe_int(v.get("评论数", 0)) for v in vs)
            total_shares = sum(_safe_int(v.get("分享数", 0)) for v in vs)
            total_collects = sum(_safe_int(v.get("收藏数", 0)) for v in vs)
            n = max(count, 1)
            stats.append({"name": name, "video_count": count,
                          "total_likes": total_likes, "total_comments": total_comments,
                          "total_shares": total_shares, "total_collects": total_collects,
                          "avg_likes": round(total_likes / n, 1), "avg_comments": round(total_comments / n, 1)})
        return stats

    tag_stats = _calc_topic_tag_stats(tag_video_map, video_tags)
    topic_stats = _calc_topic_tag_stats(topic_video_map, topic_counter)

    # ── 话题共现矩阵：同一视频中同时出现的话题对 ──
    cooccur = Counter()
    topic_cooccur_map = {}  # 话题 → 关联话题
    for v in videos:
        t = v.get("话题", "") or v.get("topics", "")
        if not t: continue
        topics_in_v = [x for x in (_clean_topic(x) for x in _split_topics(t)) if x]
        for i, t1 in enumerate(topics_in_v):
            for t2 in topics_in_v[i+1:]:
                if t1 < t2:
                    cooccur[(t1, t2)] += 1
                else:
                    cooccur[(t2, t1)] += 1
    # 取共现次数最高的前30对
    topic_cooccur_pairs = [{"topic_a": a, "topic_b": b, "count": n}
                          for (a, b), n in cooccur.most_common(30)]

    # ── 标签共现矩阵 ──
    tag_cooccur = Counter()
    for v in videos:
        tg = v.get("视频标签", "") or v.get("video_tags", "")
        if not tg: continue
        items = []
        for part in str(tg).split(","):
            for sub in part.split(";"):
                sub = sub.strip()
                if sub:
                    items.append(sub)
        tags_in_v = [x for x in items if x]
        for i, t1 in enumerate(tags_in_v):
            for t2 in tags_in_v[i+1:]:
                if t1 < t2:
                    tag_cooccur[(t1, t2)] += 1
                else:
                    tag_cooccur[(t2, t1)] += 1
    tag_cooccur_pairs = [{"tag_a": a, "tag_b": b, "count": n}
                         for (a, b), n in tag_cooccur.most_common(30)]

    # 作者统计
    author_stats = Counter()
    for v in videos:
        author = v.get("作者昵称", "") or v.get("author_nickname", "")
        if author: author_stats[author] += 1

    # 相关搜索
    search_counter = Counter(related_searches)

    _cache.update({
        "videos": videos, "comments": comments,
        "related_searches": related_searches, "loaded": True,
        "results": {},
    })

    return jsonify({
        "ok": True,
        "filename": file.filename,
        "stats": {
            # ── 概览 ──
            "overview": {
                "video_count": len(videos), "comment_count": len(comments),
                "search_count": len(related_searches),
                "total_video_likes": sum(video_likes), "total_video_comments": sum(video_comments),
                "total_video_shares": sum(video_shares), "total_video_collects": sum(video_collects),
                "avg_likes_per_video": round(sum(video_likes) / max(len(video_likes), 1), 1),
                "avg_comments_per_video": round(sum(video_comments) / max(len(video_comments), 1), 1),
                "avg_shares_per_video": round(sum(video_shares) / max(len(video_shares), 1), 1),
                "max_video_likes": max(video_likes) if video_likes else 0,
                "max_video_comments": max(video_comments) if video_comments else 0,
                "max_comment_likes": max(likes_list) if likes_list else 0,
            },
            # ── 话题分布 ──
            "topics": [{"name": k, "value": v} for k, v in topic_counter.most_common(40)],
            # ── 视频标签分布 ──
            "video_tags": [{"name": k, "value": v} for k, v in video_tags.most_common(30)],
            "tag_stats": tag_stats,
            "topic_stats": topic_stats,
            "topic_cooccur": topic_cooccur_pairs,
            "tag_cooccur": tag_cooccur_pairs,
            # ── 视频按维度排行 ──
            "top_videos_by_likes": _top_videos("点赞数", 15),
            "top_videos_by_comments": _top_videos("评论数", 15),
            "top_videos_by_shares": _top_videos("分享数", 15),
            "top_videos_by_collects": _top_videos("收藏数", 15),
            # ── 视频各项分布 ──
            "video_likes_dist": _dist_buckets(video_likes, ["0", "1-10", "11-100", "101-1000", "1001-1w", "1w+"]),
            "video_comments_dist": _dist_buckets(video_comments, ["0", "1-10", "11-100", "101-1000", "1001-1w", "1w+"]),
            "video_shares_dist": _dist_buckets(video_shares, ["0", "1-10", "11-100", "101-1000", "1001-1w", "1w+"]),
            "video_collects_dist": _dist_buckets(video_collects, ["0", "1-10", "11-100", "101-1000", "1001-1w", "1w+"]),
            # ── 评论 ──
            "comment_likes_dist": [{"name": k, "value": v} for k, v in likes_ranges.items()],
            "top_comments_by_likes": _top_comments_by_likes(20),
            # ── 高频词 ──
            "words": [{"name": k, "value": v} for k, v in word_counter.most_common(60)],
            # ── 作者 ──
            "top_authors": [{"name": k, "video_count": v} for k, v in author_stats.most_common(15)],
            # ── 相关搜索 ──
            "related_searches": related_searches,
            "top_searches": [{"name": k, "value": v} for k, v in search_counter.most_common(30)],
        }
    })


def _dist_buckets(values, labels=None):
    """数值分桶"""
    if labels is None:
        labels = ["0", "1-10", "11-100", "101-1000", "1001-1w", "1w+"]
    if not values: return [{"name": l, "value": 0} for l in labels]
    buckets = Counter()
    for v in values:
        if v == 0: buckets[labels[0]] += 1
        elif v <= 10: buckets[labels[1]] += 1
        elif v <= 100: buckets[labels[2]] += 1
        elif v <= 1000: buckets[labels[3]] += 1
        elif v <= 10000: buckets[labels[4]] += 1
        else: buckets[labels[5]] += 1
    return [{"name": l, "value": buckets.get(l, 0)} for l in labels]


# ── Step 1: 诉求提取 ───────────────────────────────────

@app.route("/api/analyze/demands", methods=["POST"])
def analyze_demands():
    if not _cache["loaded"]: return jsonify({"error": "请先上传数据"})
    if not _config.get("api_key"): return jsonify({"error": "请先配置 API Key"})

    comments = _cache["comments"]
    videos = _cache["videos"]

    # 构建上下文
    topics_list = list(set(
        _clean_topic(t) for v in videos
        for t in _split_topics(v.get("话题", "") or v.get("topics", ""))
        if _clean_topic(t)
    ))
    comment_text = _top_comments(comments, n=250, max_chars=10000)

    prompt = f"""你是用户需求分析师。从以下抖音评论数据中提取所有用户诉求。

## 数据背景
视频话题: {', '.join(topics_list[:30])}
总评论数: {len(comments)} 条

## 评论数据
{comment_text}

## 任务
从评论中提取所有你能发现的用户诉求/需求。每条诉求用以下JSON格式输出（只输出JSON）：

```json
[
  {{
    "id": 1,
    "name": "诉求名称(10字内)",
    "category": "信息获取/工具需求/学习成长/安全顾虑/情感共鸣/娱乐消遣/购买意向/其他",
    "keywords": ["关联词1", "关联词2"],
    "evidence": ["引用评论原文1", "引用评论原文2", "引用评论原文3"],
    "strength": "高/中/低",
    "description": "需求描述(30字内)"
  }}
]
```
诉求强度判断: 高=多条高赞评论提及, 中=有数条评论提及, 低=少数评论提及。
请确保覆盖评论中提到的主要内容，至少提取8-15个不同诉求。"""

    print(f"[Step1] 开始诉求提取，提示词 {len(prompt)} 字符...")
    result = None
    try:
        result = _call_ai([{"role": "user", "content": prompt}], max_tokens=8000)
        demands = _extract_json(result)
        _cache["results"]["demands"] = demands
        print(f"[Step1] 诉求提取完成，共 {len(demands)} 个诉求")
        return jsonify({"ok": True, "demands": demands, "raw": result})
    except Exception as e:
        print(f"[Step1] 诉求提取失败: {e}")
        return jsonify({"error": f"诉求提取失败: {e}", "raw": result or ""})


# ── Step 2: 深度挖掘 (多维度特征分析) ───────────────────

@app.route("/api/analyze/deep-dive", methods=["POST"])
def analyze_deep_dive():
    if not _cache["loaded"]: return jsonify({"error": "请先上传数据"})
    demands = _cache["results"].get("demands", [])
    if not demands: return jsonify({"error": "请先执行诉求提取"})

    comments = _cache["comments"]
    comment_text = _top_comments(comments, n=300, max_chars=12000)

    # 分批处理：每批最多5个诉求，确保AI有足够token输出
    batch_size = 5
    all_deep_dive = []
    all_raw = ""

    for batch_start in range(0, len(demands), batch_size):
        batch_demands = demands[batch_start:batch_start + batch_size]
        demands_str = json.dumps(batch_demands, ensure_ascii=False, indent=2)

        prompt = f"""你是用户心理与行为分析师。基于评论数据和已提取的诉求，对以下诉求进行多维度深度分析。

## 当前批次的诉求
{demands_str}

## 评论数据
{comment_text}

## 任务
对上述每个诉求，从以下4个维度进行分析。输出JSON格式：

```json
[
  {{
    "demand_id": 数字,
    "name": "诉求名称",
    "behavioral": "行为特征: 与该诉求相关的用户行为模式是什么? (80-120字)",
    "demand_characteristics": "需求特征: 用户具体想要什么? 痛点是什么? 期待什么解决方案? (80-120字)",
    "psychological": "心理特征: 深层心理动机是什么? (焦虑/炫耀/从众/求知/娱乐/安全等) (80-120字)",
    "group_portrait": "群体特征: 表达该诉求的用户画像是什么? (80-120字)",
    "pain_points": ["痛点1", "痛点2"],
    "latent_needs": ["潜在需求1", "潜在需求2"],
    "trigger_words": ["触发词1", "触发词2"]
  }}
]
```
请严格输出JSON，不要输出其他内容。"""

        result = None
        try:
            result = _call_ai([{"role": "user", "content": prompt}], max_tokens=16000, timeout=300)
            batch_result = _extract_json(result)
            if isinstance(batch_result, list):
                all_deep_dive.extend(batch_result)
            all_raw += result + "\n"
        except Exception as e:
            # 单批失败不阻断整体，记录错误继续
            error_msg = str(e)
            for d in batch_demands:
                all_deep_dive.append({
                    "demand_id": d.get("id", 0),
                    "name": d.get("name", ""),
                    "behavioral": f"[分析失败: {error_msg[:80]}]",
                    "demand_characteristics": f"[分析失败: {error_msg[:80]}]",
                    "psychological": f"[分析失败: {error_msg[:80]}]",
                    "group_portrait": f"[分析失败: {error_msg[:80]}]",
                    "pain_points": ["分析失败"],
                    "latent_needs": ["分析失败"],
                    "trigger_words": ["分析失败"]
                })

    _cache["results"]["deep_dive"] = all_deep_dive
    return jsonify({"ok": True, "deep_dive": all_deep_dive, "raw": all_raw})


# ── Step 3: 关键词-需求映射 ────────────────────────────

@app.route("/api/analyze/keywords", methods=["POST"])
def analyze_keywords():
    if not _cache["loaded"]: return jsonify({"error": "请先上传数据"})
    demands = _cache["results"].get("demands", [])
    if not demands: return jsonify({"error": "请先执行诉求提取"})

    comments = _cache["comments"]
    # 计算实际高频词
    all_text = " ".join(str(c.get("text", "")) for c in comments)
    stopwords = {"就是","这个","那个","什么","没有","可以","不是","现在","已经","还是","因为",
                 "所以","如果","虽然","但是","而且","然后","一个","一种","一些","一下","不会",
                 "为什么","怎么","怎么样","怎么办","哪里","哪个","那种","这些","那些","他们","我们",
                 "就是","真的","觉得","知道","可能","应该","需要","已经","比较","非常","特别","目前",
                 "主要","其实","一般","基本","不过","当然","只是","比如","的话","或者","还有","其他",
                 "这样","那样","那么","这么","什么","怎么","多少","第","了","在","是","的","我","你",
                 "也","都","就","要","有","不","说","看","这","那","和","会","能","很","啊","吧","呢",
                 "吗","哦","嗯","哈","呀","哎","喔","啦","哟"}
    word_freq = Counter()
    for w in _tokenize(all_text):
        if w not in stopwords and len(w) >= 2:
            word_freq[w] += 1
    top_words = word_freq.most_common(80)

    demands_str = json.dumps(demands, ensure_ascii=False, indent=2)
    words_str = "\n".join(f"{w} ({c}次)" for w, c in top_words)

    prompt = f"""你是关键词分析专家。将评论高频词与用户诉求做映射。

## 已提取诉求
{demands_str}

## 评论高频词
{words_str}

## 任务
1. 将高频词归类到对应的诉求
2. 总结什么样的话题/词汇 → 对应什么类型需求 → 暗示什么商业机会
输出JSON:

```json
{{
  "keyword_mapping": [
    {{
      "demand_id": 1,
      "demand_name": "诉求名",
      "related_words": ["词1", "词2"],
      "sentiment": "正面/负面/中性",
      "insight": "这些词反映了什么(1句话)"
    }}
  ],
  "demand_type_summary": [
    {{
      "type": "需求类型名",
      "trigger_pattern": "看到什么词→判断是这类需求",
      "total_mentions_estimate": 100,
      "opportunity_signal": "商业机会信号"
    }}
  ]
}}
```"""

    result = None
    try:
        result = _call_ai([{"role": "user", "content": prompt}], max_tokens=8000)
        kw_data = _extract_json(result)
        _cache["results"]["keywords"] = kw_data
        return jsonify({"ok": True, "keywords": kw_data, "raw": result})
    except Exception as e:
        return jsonify({"error": f"关键词分析失败: {e}", "raw": result or ""})


# ── Step 4: 机会评估 ───────────────────────────────────

@app.route("/api/analyze/opportunity", methods=["POST"])
def analyze_opportunity():
    if not _cache["loaded"]: return jsonify({"error": "请先上传数据"})
    demands = _cache["results"].get("demands", [])
    deep_dive = _cache["results"].get("deep_dive", [])
    keywords = _cache["results"].get("keywords", {})
    if not demands: return jsonify({"error": "请先执行诉求提取"})

    context = {
        "demands": demands,
        "deep_dive": deep_dive,
        "keyword_mapping": keywords.get("keyword_mapping", []),
    }

    prompt = f"""你是商业机会评估专家。基于用户诉求分析结果，评估商业价值。

## 分析数据
{json.dumps(context, ensure_ascii=False, indent=2)[:6000]}

## 任务
对每个诉求评估商业机会，并选出TOP 3。输出JSON:

```json
{{
  "opportunities": [
    {{
      "demand_id": 1,
      "demand_name": "诉求名",
      "market_size_estimate": "大规模/中等/小众",
      "willingness_to_pay": "高/中/低",
      "competition_level": "激烈/一般/蓝海",
      "feasibility": "高/中/低",
      "recommended_approach": "建议的切入方式(50字)",
      "score": 85
    }}
  ],
  "top3": [
    {{
      "rank": 1,
      "demand_name": "诉求名",
      "reason": "为什么排第一(50字)",
      "first_step": "第一步该做什么"
    }}
  ],
  "risk_warnings": ["需要注意的风险1", "风险2"]
}}
```

评分逻辑: 需求规模大 + 付费意愿高 + 竞争低 = 高分。"""

    result = None
    try:
        result = _call_ai([{"role": "user", "content": prompt}], max_tokens=8000)
        opp_data = _extract_json(result)
        _cache["results"]["opportunity"] = opp_data
        return jsonify({"ok": True, "opportunity": opp_data, "raw": result})
    except Exception as e:
        return jsonify({"error": f"机会评估失败: {e}", "raw": result or ""})


# ── Step 5: 行动方案 ───────────────────────────────────

@app.route("/api/analyze/action-plan", methods=["POST"])
def analyze_action_plan():
    if not _cache["loaded"]: return jsonify({"error": "请先上传数据"})
    demands = _cache["results"].get("demands", [])
    deep_dive = _cache["results"].get("deep_dive", [])
    opportunity = _cache["results"].get("opportunity", {})
    if not demands: return jsonify({"error": "请先执行诉求提取"})

    context = {
        "demands": demands,
        "deep_dive": deep_dive,
        "opportunity": opportunity,
    }

    prompt = f"""你是内容策略与产品专家。基于用户需求分析，给出可执行的行动方案。

## 分析数据
{json.dumps(context, ensure_ascii=False, indent=2)[:6000]}

## 任务
输出具体可执行的行动方案。用JSON格式:

```json
{{
  "immediate_actions": [
    {{
      "action": "具体行动(30字)",
      "how": "怎么做(工具/平台/方法)",
      "target": "面向谁",
      "expected_result": "预期效果",
      "effort": "低/中/高",
      "timeline": "1-7天"
    }}
  ],
  "content_strategy": {{
    "recommended_topics": ["选题1", "选题2"],
    "content_formats": ["格式1", "格式2"],
    "publishing_rhythm": "发布节奏建议",
    "hook_templates": ["开头话术1", "开头话术2"]
  }},
  "product_ideas": [
    {{
      "product": "产品/服务名",
      "description": "简要描述",
      "target_users": "目标用户",
      "monetization": "变现方式",
      "mvp": "最小可行产品是什么"
    }}
  ],
  "keywords_to_target": ["关键词1", "关键词2"],
  "30_day_roadmap": {{
    "week1": "第1-7天做什么",
    "week2": "第8-14天做什么",
    "week3_4": "第15-30天做什么"
  }}
}}
```"""

    result = None
    try:
        result = _call_ai([{"role": "user", "content": prompt}], max_tokens=8000)
        plan_data = _extract_json(result)
        _cache["results"]["action_plan"] = plan_data
        return jsonify({"ok": True, "action_plan": plan_data, "raw": result})
    except Exception as e:
        return jsonify({"error": f"行动方案生成失败: {e}", "raw": result or ""})


# ── 获取所有结果 ───────────────────────────────────────

@app.route("/api/analyze/all-results")
def all_results():
    return jsonify(_cache["results"])


# ── Excel 导出 ─────────────────────────────────────────

@app.route("/api/export-report")
def export_report():
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    wb = Workbook()
    header_font = Font(bold=True, size=12)
    header_fill = PatternFill(start_color="FFF0F3", end_color="FFF0F3", fill_type="solid")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))

    def write_header(ws, headers, row=1):
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col, value=h)
            cell.font = header_font; cell.fill = header_fill; cell.border = thin_border

    # Sheet 1: 数据统计
    ws1 = wb.active; ws1.title = "数据统计"
    stats = [
        ["视频数", _cache.get("videos", []) and len(_cache["videos"]) or 0],
        ["评论数", len(_cache.get("comments", []))],
        ["相关搜索数", len(_cache.get("related_searches", []))],
    ]
    write_header(ws1, ["指标", "数值"])
    for i, (k, v) in enumerate(stats, 2):
        ws1.cell(row=i, column=1, value=k).border = thin_border
        ws1.cell(row=i, column=2, value=v).border = thin_border

    # Sheet 2: 话题分布
    ws2 = wb.create_sheet("话题分布")
    write_header(ws2, ["话题", "出现次数"])
    topic_counter = Counter()
    for v in _cache.get("videos", []):
        t = v.get("话题", "") or v.get("topics", "")
        if t:
            for topic in _split_topics(t):
                topic = _clean_topic(topic)
                if topic and len(topic) > 1: topic_counter[topic] += 1
    for i, (k, v) in enumerate(topic_counter.most_common(50), 2):
        ws2.cell(row=i, column=1, value=k).border = thin_border
        ws2.cell(row=i, column=2, value=v).border = thin_border

    # Sheet 3: 高频词
    ws3 = wb.create_sheet("评论高频词")
    write_header(ws3, ["词语", "出现次数"])
    all_text = " ".join(str(c.get("text", "")) for c in _cache.get("comments", []))
    stopwords = {"就是","这个","那个","什么","没有","可以","不是","现在","已经","还是","因为",
                 "所以","如果","虽然","但是","而且","然后","一个","一种","一些","一下","不会",
                 "为什么","怎么","怎么样","怎么办","哪里","哪个","那种","这些","那些","他们","我们",
                 "就是","真的","觉得","知道","可能","应该","需要","已经","比较","非常","特别","目前",
                 "主要","其实","一般","基本","不过","当然","只是","比如","的话","或者","还有","其他",
                 "这样","那样","那么","这么","什么","怎么","多少","第","了","在","是","的","我","你",
                 "也","都","就","要","有","不","说","看","这","那","和","会","能","很","啊","吧","呢",
                 "吗","哦","嗯","哈","呀","哎","喔","啦","哟"}
    wf = Counter()
    for w in _tokenize(all_text):
        if w not in stopwords and len(w) >= 2: wf[w] += 1
    for i, (k, v) in enumerate(wf.most_common(100), 2):
        ws3.cell(row=i, column=1, value=k).border = thin_border
        ws3.cell(row=i, column=2, value=v).border = thin_border

    # Sheet 4: 用户诉求
    ws4 = wb.create_sheet("用户诉求")
    write_header(ws4, ["ID", "诉求名称", "类别", "强度", "关键词", "描述", "评论证据"])
    for i, d in enumerate(_cache["results"].get("demands", []), 2):
        ws4.cell(row=i, column=1, value=d.get("id", i-1)).border = thin_border
        ws4.cell(row=i, column=2, value=d.get("name", "")).border = thin_border
        ws4.cell(row=i, column=3, value=d.get("category", "")).border = thin_border
        ws4.cell(row=i, column=4, value=d.get("strength", "")).border = thin_border
        ws4.cell(row=i, column=5, value=", ".join(d.get("keywords", []))).border = thin_border
        ws4.cell(row=i, column=6, value=d.get("description", "")).border = thin_border
        ws4.cell(row=i, column=7, value="\n".join(d.get("evidence", []))).border = thin_border

    # Sheet 5: 深度分析
    ws5 = wb.create_sheet("深度分析")
    write_header(ws5, ["诉求ID", "诉求名称", "行为特征", "需求特征", "心理特征", "群体特征", "痛点", "潜在需求"])
    for i, d in enumerate(_cache["results"].get("deep_dive", []), 2):
        ws5.cell(row=i, column=1, value=d.get("demand_id", i-1)).border = thin_border
        ws5.cell(row=i, column=2, value=d.get("name", "")).border = thin_border
        ws5.cell(row=i, column=3, value=d.get("behavioral", "")).border = thin_border
        ws5.cell(row=i, column=4, value=d.get("demand_characteristics", "")).border = thin_border
        ws5.cell(row=i, column=5, value=d.get("psychological", "")).border = thin_border
        ws5.cell(row=i, column=6, value=d.get("group_portrait", "")).border = thin_border
        ws5.cell(row=i, column=7, value="\n".join(d.get("pain_points", []))).border = thin_border
        ws5.cell(row=i, column=8, value="\n".join(d.get("latent_needs", []))).border = thin_border

    # Sheet 6: 机会评估
    ws6 = wb.create_sheet("机会评估")
    write_header(ws6, ["诉求名称", "市场规模", "付费意愿", "竞争程度", "可行性", "评分", "建议切入方式"])
    for i, o in enumerate(_cache["results"].get("opportunity", {}).get("opportunities", []), 2):
        ws6.cell(row=i, column=1, value=o.get("demand_name", "")).border = thin_border
        ws6.cell(row=i, column=2, value=o.get("market_size_estimate", "")).border = thin_border
        ws6.cell(row=i, column=3, value=o.get("willingness_to_pay", "")).border = thin_border
        ws6.cell(row=i, column=4, value=o.get("competition_level", "")).border = thin_border
        ws6.cell(row=i, column=5, value=o.get("feasibility", "")).border = thin_border
        ws6.cell(row=i, column=6, value=o.get("score", "")).border = thin_border
        ws6.cell(row=i, column=7, value=o.get("recommended_approach", "")).border = thin_border

    # Sheet 7: 行动方案
    ws7 = wb.create_sheet("行动方案")
    ap = _cache["results"].get("action_plan", {})
    write_header(ws7, ["类型", "内容"])
    row = 2
    for action in ap.get("immediate_actions", []):
        ws7.cell(row=row, column=1, value="立即行动").border = thin_border
        ws7.cell(row=row, column=2, value=f"{action.get('action','')} | 怎么做:{action.get('how','')} | 预期:{action.get('expected_result','')}").border = thin_border
        row += 1
    cs = ap.get("content_strategy", {})
    if cs:
        ws7.cell(row=row, column=1, value="推荐选题").border = thin_border
        ws7.cell(row=row, column=2, value="\n".join(cs.get("recommended_topics", []))).border = thin_border
        row += 1
        ws7.cell(row=row, column=1, value="内容格式").border = thin_border
        ws7.cell(row=row, column=2, value="\n".join(cs.get("content_formats", []))).border = thin_border
        row += 1
    for pi in ap.get("product_ideas", []):
        ws7.cell(row=row, column=1, value="产品idea").border = thin_border
        ws7.cell(row=row, column=2, value=f"{pi.get('product','')}: {pi.get('description','')} | MVP: {pi.get('mvp','')} | 变现: {pi.get('monetization','')}").border = thin_border
        row += 1
    roadmap = ap.get("30_day_roadmap", {})
    if roadmap:
        for k, v in roadmap.items():
            ws7.cell(row=row, column=1, value=k).border = thin_border
            ws7.cell(row=row, column=2, value=v).border = thin_border
            row += 1

    # 保存
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="需求分析报告.xlsx")


if __name__ == "__main__":
    proxy = _get_proxy()
    print(f"[启动] 代理检测: {proxy or '未检测到，使用直连'}")
    print(f"[启动] API: {_config['base_url']}  模型: {_config['model']}")
    print(f"[启动] 访问 http://127.0.0.1:5001")
    # 自动打开浏览器（延迟1秒等Flask启动完成）
    def _open_browser():
        time.sleep(1.5)
        webbrowser.open("http://127.0.0.1:5001")
    threading.Thread(target=_open_browser, daemon=True).start()
    app.run(host="127.0.0.1", port=5001, debug=False)
