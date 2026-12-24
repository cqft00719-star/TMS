import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
import datetime
from datetime import timezone, timedelta
import uuid, io, base64, requests, zipfile, os, time, json, re
from urllib.parse import quote, urlparse, parse_qs
from PIL import Image, ImageDraw, ImageFont, ImageOps

HKT = timezone(timedelta(hours=8))
def now_hk(): return datetime.datetime.now(HKT)
def today_hk(): return now_hk().date()

def get_gcp_info():
    try:
        if "gcp_service_account" in st.secrets:
            return dict(st.secrets["gcp_service_account"])
    except Exception:
        pass
    try:
        if "GCP_JSON" in st.secrets:
            v = st.secrets["GCP_JSON"]
            if isinstance(v, dict):
                return dict(v)
            s = str(v).strip()
            if s.startswith("{"):
                return json.loads(s)
            return json.loads(base64.b64decode(s).decode())
    except Exception:
        pass
    s = os.getenv("GCP_JSON", "").strip()
    if s:
        if s.startswith("{"):
            return json.loads(s)
        return json.loads(base64.b64decode(s).decode())
    return None

try:
    from streamlit_autorefresh import st_autorefresh
    st_autorefresh(interval=60*1000, key="tms_autorefresh_60s")
except:
    pass

st.set_page_config(page_title="TMS V61 Scan QR", layout="wide", page_icon="🚚")

NEW_FEES = ["隧道費","登記費","停車費","交倉附加費","其他"]
# V50-V53: 已刪除 通行 SCAN / 曲奇認相全部功能
# V54: 任務管理加搜尋 (文字 + 狀態 + 日期)
# V55: 新單 / 修改單 WhatsApp 通知加 PDF Attachment
# V56: 修復 PDF 中文黑格仔 (reportlab 失敗)
# V57: PDF 改用 PIL 畫圖做 PDF
# V58: WhatsApp PDF 版面改返做一直用緊嘅「打印」版面，其他功能唔郁
# V59: 修復 POD Search 搵唔到單 - POD 搜尋改做搜晒全部 Jobs，唔再只限自己單 / Pending單，補返 POD 斷尾 Code
# V60: POD 頁加 日期 Filter，方便司機按日期收窄搜尋範圍
# V61: 修復 POD 今日/聽日/昨日 Button 撳咗冇反應 - 唔再直接改 Widget 自己個 Key，改用獨立 session_state + on_click

EVO_BASE_URL = "https://evolution-api-production-5d91de27.up.railway.app"
EVO_INSTANCE = "my WhatsApps"
EVO_API_KEY = st.secrets["EVO_API_KEY"]
ULTRAMSG_GROUP_ID = "120363413020795341@g.us"
MY_WHATSAPP = st.secrets.get("MY_WHATSAPP", "")
DAILY_AUTO_HOUR = 17
DAILY_AUTO_MINUTE = 0
APP_URL = ""
try:
    APP_URL = str(st.secrets.get("APP_URL", "")).strip()
except:
    APP_URL = ""

def get_qr_url_for_job(jid):
    if APP_URL:
        base = APP_URL.rstrip("/")
        return f"{base}/?job={quote(str(jid).strip())}"
    return str(jid).strip()

def make_qr_img_tag(jid, size=220):
    data = quote(get_qr_url_for_job(jid))
    url = f"https://api.qrserver.com/v1/create-qr-code/?size={size}x{size}&margin=10&data={data}"
    return url

def extract_job_from_qr_text(text):
    if not text:
        return ""
    s = str(text).strip()
    try:
        if "job=" in s.lower():
            qs = parse_qs(urlparse(s).query)
            for k, vals in qs.items():
                if k.lower() == "job" and vals:
                    m = re.search(r"JOB-[A-Z0-9\-]+", vals[0].upper())
                    if m:
                        return m.group(0)
    except:
        pass
    m = re.search(r"JOB-[A-Z0-9\-]+", s.upper())
    if m:
        return m.group(0)
    return ""

def decode_qr_from_bytes(img_bytes):
    try:
        import numpy as np
        import cv2
    except Exception as e:
        return "", "", f"未裝 opencv，請喺 requirements.txt 加 opencv-python-headless 同 numpy 再 Reboot：{e}"
    try:
        pil_img = Image.open(io.BytesIO(img_bytes))
        pil_img = ImageOps.exif_transpose(pil_img).convert("RGB")
        for angle in [0, 90, 180, 270]:
            base = pil_img.rotate(angle, expand=True) if angle != 0 else pil_img
            for scale in [1.0, 2.0, 3.0, 1.5, 0.8]:
                w, h = base.size
                resized = base.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
                arr = np.array(resized)
                gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
                try:
                    gray = cv2.equalizeHist(gray)
                except:
                    pass
                detector = cv2.QRCodeDetector()
                try:
                    data, _, _ = detector.detectAndDecode(gray)
                    if data:
                        jid = extract_job_from_qr_text(data)
                        if jid:
                            return jid, data, ""
                except:
                    pass
                try:
                    _, th = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                    data2, _, _ = detector.detectAndDecode(th)
                    if data2:
                        jid = extract_job_from_qr_text(data2)
                        if jid:
                            return jid, data2, ""
                except:
                    pass
                try:
                    wqr = cv2.wechat_qrcode_WeChatQRCode()
                    res, _ = wqr.detectAndDecode(gray)
                    for d in res:
                        if d:
                            jid = extract_job_from_qr_text(d)
                            if jid:
                                return jid, d, ""
                except:
                    pass
        try:
            from pyzbar.pyzbar import decode as pyzbar_decode
            decoded_list = pyzbar_decode(pil_img)
            for d in decoded_list:
                txt = d.data.decode("utf-8", errors="ignore")
                jid = extract_job_from_qr_text(txt)
                if jid:
                    return jid, txt, ""
        except:
            pass
        return "", "", "認唔到 QR，請影近啲、對正個 QR Code、唔好反光再影多次。"
    except Exception as e:
        return "", "", f"解 QR 失敗：{e}"

def render_qr_scanner(key_prefix, title="📷 Scan 單上面 QR Code"):
    with st.expander(title, expanded=False):
        st.caption("會開後鏡頭，一對正張單上面個 QR Code 就即刻認到。認到之後請撳下面嗰個綠色大制，就會跳去嗰張單。")
        if not APP_URL:
            st.warning("⚠️ 未 Set APP_URL，Scan 到之後撳綠色大制都跳唔到。請去 Streamlit Secrets 加：APP_URL = \"https://你個TMS網址.streamlit.app\"，加完 Reboot。未加之前，請用下面「Copy JobID + 手打」嗰個方法，一樣跳到。")
        app_url_js = (APP_URL or "").rstrip("/")
        scanner_html = f"""
        <div style="font-family:sans-serif;">
          <video id="v53_video_{key_prefix}" playsinline muted style="width:100%; max-width:420px; border:2px solid #000; border-radius:8px; background:#000;"></video>
          <div id="v53_status_{key_prefix}" style="margin:8px 0; font-weight:bold;">📷 緊開後鏡頭...</div>
          <button id="v53_start_{key_prefix}" style="padding:12px 18px; font-size:17px; background:#000; color:#fff; border-radius:8px; margin-right:8px;">📷 開後鏡頭 Scan</button>
          <button id="v53_stop_{key_prefix}" style="padding:12px 18px; font-size:17px;">⏹️ 停</button>
          <div id="v53_result_{key_prefix}" style="display:none; margin-top:14px; padding:16px; background:#e8f5e9; border:3px solid #2e7d32; border-radius:10px;">
            <div id="v53_result_text_{key_prefix}" style="font-size:20px; font-weight:bold; margin-bottom:12px; word-break:break-all;"></div>
            <a id="v53_goto_{key_prefix}" href="#" target="_top" style="display:block; text-align:center; padding:18px 10px; font-size:20px; font-weight:bold; background:#2e7d32; color:#fff; text-decoration:none; border-radius:10px;">✅ 撳呢度去嗰張單</a>
            <button id="v53_copy_{key_prefix}" style="display:block; width:100%; margin-top:10px; padding:14px 10px; font-size:17px; background:#fff; border:2px solid #2e7d32; border-radius:10px;">📋 Copy 呢個 JobID</button>
            <div id="v53_copy_msg_{key_prefix}" style="font-size:13px; color:#2e7d32; margin-top:6px;"></div>
            <div style="font-size:13px; color:#555; margin-top:8px;">撳完綠色大制之後，下面「選擇要上傳 POD 嘅單」會自動跳去嗰張單。如果撳完都跳唔到，即係未 Set APP_URL，請撳 Copy，再去下面「手打 JobID」嗰度 Paste，撳「✅ 用呢個 JobID」一樣跳到。</div>
          </div>
          <div style="font-size:12px; color:#666; margin-top:8px;">如果瀏覽器問你俾唔俾用鏡頭，請撳 Allow / 允許。開唔到後鏡頭，請用下面「上傳 QR 相」。</div>
          <canvas id="v53_canvas_{key_prefix}" style="display:none;"></canvas>
        </div>
        <script src="https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js"></script>
        <script>
        (function(){{
          const APP_URL = "{app_url_js}";
          const vid = document.getElementById("v53_video_{key_prefix}");
          const statusEl = document.getElementById("v53_status_{key_prefix}");
          const canvas = document.getElementById("v53_canvas_{key_prefix}");
          const resultBox = document.getElementById("v53_result_{key_prefix}");
          const resultText = document.getElementById("v53_result_text_{key_prefix}");
          const gotoLink = document.getElementById("v53_goto_{key_prefix}");
          const copyBtn = document.getElementById("v53_copy_{key_prefix}");
          const copyMsg = document.getElementById("v53_copy_msg_{key_prefix}");
          let stream = null; let raf = null; let done = false; let scanned = "";
          async function start(){{
            done = false; scanned = "";
            resultBox.style.display = "none";
            statusEl.innerText = "📷 緊開後鏡頭...";
            try{{
              stream = await navigator.mediaDevices.getUserMedia({{ video: {{ facingMode: {{ exact: "environment" }} }}, audio: false }});
            }} catch(e) {{
              try{{
                stream = await navigator.mediaDevices.getUserMedia({{ video: {{ facingMode: "environment" }}, audio: false }});
              }} catch(e2) {{
                statusEl.innerText = "❌ 開唔到後鏡頭，請用下面「上傳 QR 相」：" + e2;
                return;
              }}
            }}
            vid.srcObject = stream; await vid.play();
            statusEl.innerText = "✅ 已經開咗後鏡頭，對正張單上面個 QR Code...";
            const ctx = canvas.getContext("2d");
            function tick(){{
              if(done) return;
              if(vid.readyState === vid.HAVE_ENOUGH_DATA){{
                canvas.width = vid.videoWidth; canvas.height = vid.videoHeight;
                ctx.drawImage(vid, 0, 0, canvas.width, canvas.height);
                const img = ctx.getImageData(0, 0, canvas.width, canvas.height);
                const code = jsQR(img.data, img.width, img.height, {{ inversionAttempts: "attemptBoth" }});
                if(code && code.data){{
                  const m = code.data.toUpperCase().match(/JOB-[A-Z0-9\\-]+/);
                  if(m){{
                    done = true; scanned = m[0];
                    if(stream) stream.getTracks().forEach(t=>t.stop());
                    statusEl.innerText = "✅ Scan 到：" + scanned;
                    resultText.innerText = "✅ Scan 到：" + scanned;
                    if(APP_URL){{
                      gotoLink.href = APP_URL + "/?job=" + encodeURIComponent(scanned);
                      gotoLink.innerText = "✅ 撳呢度去 " + scanned;
                      gotoLink.style.display = "block";
                    }} else {{
                      gotoLink.style.display = "none";
                      resultText.innerText = "✅ Scan 到：" + scanned + "（未 Set APP_URL，綠色大制跳唔到，請撳下面 Copy，再去下面手打嗰度 Paste）";
                    }}
                    resultBox.style.display = "block";
                    return;
                  }}
                }}
              }}
              raf = requestAnimationFrame(tick);
            }}
            tick();
          }}
          copyBtn.onclick = async function(){{
            if(!scanned) return;
            try{{ await navigator.clipboard.writeText(scanned); copyMsg.innerText = "✅ 已 Copy：" + scanned + "，去下面手打嗰度 Paste 就得"; }}
            catch(e){{ copyMsg.innerText = "請手抄呢個 JobID：" + scanned; }}
          }};
          document.getElementById("v53_start_{key_prefix}").onclick = start;
          document.getElementById("v53_stop_{key_prefix}").onclick = function(){{
            done = true; if(raf) cancelAnimationFrame(raf);
            if(stream) stream.getTracks().forEach(t=>t.stop());
            statusEl.innerText = "⏹️ 已停";
          }};
        }})();
        </script>
        """
        st.components.v1.html(scanner_html, height=900)
        st.caption("上面嗰個 Scan 唔到？用下面呢個 Upload，一樣得。")
        up = st.file_uploader("🖼️ 上傳 QR 相（影咗相喺電話入面都得）", type=["jpg", "png", "jpeg"], key=f"v53_qr_up_{key_prefix}")
        if up is not None:
            jid, raw, err = decode_qr_from_bytes(up.getvalue())
            if jid:
                st.session_state["qr_job"] = jid
                try:
                    st.query_params["job"] = jid
                except:
                    pass
                st.success(f"✅ Scan 到：{jid}")
                st.rerun()
            elif err:
                st.warning(err)
        manual = st.text_input("⌨️ Scan 唔到？手打 JobID（上面 Copy 咗之後喺呢度 Paste）", placeholder="例如：JOB-1201-AB12", key=f"v53_qr_manual_{key_prefix}")
        if st.button("✅ 用呢個 JobID", key=f"v53_qr_manual_btn_{key_prefix}"):
            jid = extract_job_from_qr_text(manual)
            if jid:
                st.session_state["qr_job"] = jid
                try:
                    st.query_params["job"] = jid
                except:
                    pass
                st.success(f"✅ 已鎖定：{jid}")
                st.rerun()
            else:
                st.error("打錯咗，要打 JOB- 開頭嗰個編號，例如 JOB-1201-AB12")
        if st.session_state.get("qr_job"):
            if st.button(f"❌ 清除已 Scan 嘅單 {st.session_state.get('qr_job')}", key=f"v53_qr_clear_{key_prefix}"):
                st.session_state["qr_job"] = ""
                try:
                    st.query_params.clear()
                except:
                    pass
                st.rerun()

def send_ultramsg_message(to, body):
    try:
        url = f"{EVO_BASE_URL}/message/sendText/{quote(EVO_INSTANCE)}"
        headers = {"apikey": EVO_API_KEY, "Content-Type": "application/json"}
        r = requests.post(url, json={"number": to, "text": body}, headers=headers, timeout=20)
        return r.status_code in [200, 201], r.text[:500]
    except Exception as e:
        return False, str(e)

def send_ultramsg_document(to, file_path, caption=""):
    try:
        with open(file_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("utf-8")
        url = f"{EVO_BASE_URL}/message/sendMedia/{quote(EVO_INSTANCE)}"
        headers = {"apikey": EVO_API_KEY, "Content-Type": "application/json"}
        payload = {"number": to, "mediatype": "document", "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "caption": caption, "media": b64, "fileName": os.path.basename(file_path)}
        r = requests.post(url, json=payload, headers=headers, timeout=60)
        return r.status_code in [200, 201], r.text[:1000]
    except Exception as e:
        return False, str(e)

def _get_chinese_font_path():
    font_path = "/tmp/SourceHanSansTC-Regular.otf"
    if os.path.exists(font_path) and os.path.getsize(font_path) > 100000:
        return font_path
    urls = [
        "https://cdn.jsdelivr.net/gh/adobe-fonts/source-han-sans@release/OTF/TraditionalChinese/SourceHanSansTC-Regular.otf",
        "https://raw.githubusercontent.com/adobe-fonts/source-han-sans/release/OTF/TraditionalChinese/SourceHanSansTC-Regular.otf",
        "https://github.com/adobe-fonts/source-han-sans/raw/release/OTF/TraditionalChinese/SourceHanSansTC-Regular.otf",
    ]
    for u in urls:
        try:
            rr = requests.get(u, timeout=60)
            if rr.status_code == 200 and len(rr.content) > 100000:
                with open(font_path, "wb") as f:
                    f.write(rr.content)
                return font_path
        except Exception as e:
            print(f"download font fail {u}: {e}")
            continue
    return None

def generate_order_pdf_bytes(jobs):
    try:
        from PIL import Image as PILImage, ImageDraw as PILDraw
        if isinstance(jobs, dict):
            jobs = [jobs]
        font_path = _get_chinese_font_path()
        def _font(size):
            try:
                if font_path:
                    return ImageFont.truetype(font_path, size)
            except Exception as e:
                print(f"load chinese font fail {e}")
            try:
                return ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", size)
            except Exception:
                return ImageFont.load_default()
        f_title = _font(44)
        f_info = _font(26)
        f_section = _font(30)
        f_label = _font(28)
        f_body = _font(28)
        f_small = _font(24)
        pages = []
        for job in jobs:
            W, H = 1240, 1754
            img = PILImage.new("RGB", (W, H), "white")
            d = PILDraw.Draw(img)
            M = 55
            R = W - M
            d.rectangle([M, M, R, 1080], outline="black", width=3)
            x0 = M + 22
            y = M + 22
            d.text((x0, y), "運輸訂單 Transport Order", font=f_title, fill="black")
            y += 62
            jid = str(job.get("JobID", ""))
            date_str = str(job.get("Date", ""))
            pickup = str(job.get("PickupTime", ""))
            delivery = str(job.get("DeliveryTime", ""))
            expected = f"{date_str} {pickup}-{delivery}".strip()
            d.text((x0, y), f"JobID: {jid}", font=f_info, fill="black"); y += 36
            d.text((x0, y), f"Internal: {job.get('InternalNo','')}", font=f_info, fill="black"); y += 36
            d.text((x0, y), f"預計: {expected}", font=f_info, fill="black")
            qr_y = M + 22
            try:
                qr_url = make_qr_img_tag(jid, size=220)
                rr = requests.get(qr_url, timeout=10)
                if rr.status_code == 200:
                    qr_img = PILImage.open(io.BytesIO(rr.content)).convert("RGB").resize((200, 200))
                    img.paste(qr_img, (R - 220, qr_y))
                    d.rectangle([R - 220, qr_y, R - 20, qr_y + 200], outline="black", width=1)
                    d.text((R - 210, qr_y + 208), "Scan 入單 / POD", font=f_small, fill="black")
                    d.text((R - 210, qr_y + 235), jid, font=f_small, fill="black")
            except Exception:
                pass
            y = M + 290
            left = M + 22
            right = R - 22
            def wrap_lines(text, max_chars):
                text = str(text if text is not None else "")
                out = []
                for part in text.split("\n"):
                    if part == "":
                        out.append("")
                    else:
                        for k in range(0, len(part), max_chars):
                            out.append(part[k:k+max_chars])
                return out if out else [""]
            def draw_row(label, value, second_label=None, second_value=None, label_w=170):
                nonlocal y
                if second_label is None:
                    lines = wrap_lines(value, 52)
                else:
                    lines = wrap_lines(value, 28)
                    lines2 = wrap_lines(second_value, 14)
                    lines = lines if len(lines) >= len(lines2) else lines2
                rh = max(52, len(lines) * 36 + 16)
                d.rectangle([left, y, left + label_w, y + rh], fill="#F2F2F2", outline="black", width=1)
                d.text((left + 10, y + 10), label, font=f_label, fill="black")
                if second_label is None:
                    d.rectangle([left + label_w, y, right, y + rh], outline="black", width=1)
                    yy = y + 10
                    for ln in wrap_lines(value, 52):
                        d.text((left + label_w + 10, yy), ln, font=f_body, fill="black"); yy += 36
                else:
                    mid = left + 640
                    d.rectangle([left + label_w, y, mid, y + rh], outline="black", width=1)
                    yy = y + 10
                    for ln in wrap_lines(value, 28):
                        d.text((left + label_w + 10, yy), ln, font=f_body, fill="black"); yy += 36
                    d.rectangle([mid, y, mid + 110, y + rh], fill="#F2F2F2", outline="black", width=1)
                    d.text((mid + 10, y + 10), second_label, font=f_label, fill="black")
                    d.rectangle([mid + 110, y, right, y + rh], outline="black", width=1)
                    yy = y + 10
                    for ln in wrap_lines(second_value, 14):
                        d.text((mid + 120, yy), ln, font=f_body, fill="black"); yy += 36
                y += rh
            def draw_section(title):
                nonlocal y
                y += 18
                d.text((left, y), title, font=f_section, fill="black")
                y += 42
            d.rectangle([left, y, left + 170, y + 52], fill="#F2F2F2", outline="black", width=1)
            d.text((left + 10, y + 10), "客戶 Client", font=f_label, fill="black")
            d.rectangle([left + 170, y, left + 860, y + 52], outline="black", width=1)
            d.text((left + 180, y + 10), str(job.get("Client", "")), font=f_body, fill="black")
            d.rectangle([left + 860, y, left + 970, y + 52], fill="#F2F2F2", outline="black", width=1)
            d.text((left + 870, y + 10), "Zone", font=f_label, fill="black")
            d.rectangle([left + 970, y, right, y + 52], outline="black", width=1)
            d.text((left + 980, y + 10), str(job.get("Zone", "")), font=f_body, fill="black")
            y += 52
            draw_section("起點 Pickup")
            draw_row("地址 From", job.get("From", ""))
            draw_row("聯絡人", job.get("From_Contact", ""), "電話", job.get("From_Phone", ""))
            draw_row("提貨時間", job.get("PickupTime", ""))
            draw_section("終點 Delivery")
            draw_row("地址 To", job.get("To", ""))
            draw_row("聯絡人", job.get("To_Contact", ""), "電話", job.get("To_Phone", ""))
            draw_row("送貨時間", job.get("DeliveryTime", ""))
            draw_section("貨物資料 Cargo")
            draw_row("詳細明細", job.get("CargoDetail", ""))
            draw_row("備註", job.get("Notes", ""))
            y += 28
            d.text((left, y), "司機簽收: __________________", font=f_body, fill="black")
            d.text((left + 460, y), "客戶簽收: __________________", font=f_body, fill="black")
            d.text((right - 240, y), f"日期: {date_str}", font=f_body, fill="black")
            pages.append(img)
        buf = io.BytesIO()
        if len(pages) == 1:
            pages[0].save(buf, format="PDF", resolution=150.0)
        else:
            pages[0].save(buf, format="PDF", save_all=True, append_images=pages[1:], resolution=150.0)
        buf.seek(0)
        return buf.getvalue()
    except Exception as e:
        print(f"generate_order_pdf fail {e}")
        import traceback; traceback.print_exc()
        return None

def send_whatsapp_pdf(to, jobs, caption, filename="Order.pdf"):
    try:
        pdf_bytes = generate_order_pdf_bytes(jobs)
        if not pdf_bytes:
            return send_ultramsg_message(to, caption)
        b64 = base64.b64encode(pdf_bytes).decode("utf-8")
        url = f"{EVO_BASE_URL}/message/sendMedia/{quote(EVO_INSTANCE)}"
        headers = {"apikey": EVO_API_KEY, "Content-Type": "application/json"}
        payload = {"number": to, "mediatype": "document", "mimetype": "application/pdf", "caption": caption, "media": b64, "fileName": filename}
        r = requests.post(url, json=payload, headers=headers, timeout=60)
        if r.status_code in [200, 201]:
            return True, r.text[:500]
        return send_ultramsg_message(to, caption + "\n(PDF 發送失敗，已改發文字)")
    except Exception as e:
        try:
            return send_ultramsg_message(to, caption)
        except Exception as e2:
            return False, str(e2)

def send_whatsapp_to_ops(message):
    return send_ultramsg_message(ULTRAMSG_GROUP_ID, message)
def send_whatsapp_to_me(message):
    if not MY_WHATSAPP:
        return False, "MY_WHATSAPP 未設定"
    return send_ultramsg_message(MY_WHATSAPP, message)

def send_excel_to_me(file_bytes, filename, caption):
    try:
        if not MY_WHATSAPP:
            return False, "MY_WHATSAPP 未設定"
        b64 = base64.b64encode(file_bytes).decode()
        url = f"{EVO_BASE_URL}/message/sendMedia/{quote(EVO_INSTANCE)}"
        headers = {"apikey": EVO_API_KEY, "Content-Type": "application/json"}
        payload = {"number": MY_WHATSAPP, "mediatype": "document", "mimetype": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "caption": caption, "media": b64, "fileName": filename}
        r = requests.post(url, json=payload, headers=headers, timeout=60)
        return r.status_code in [200, 201], r.text[:500]
    except Exception as e:
        return False, str(e)

def notify_new_order(job_dict, operator_name=""):
    try:
        msg = f"🆕{job_dict.get('JobID','')} | {job_dict.get('InternalNo','')}\n👤 {job_dict.get('Client','')}\n📍 {job_dict.get('From','')} -> {job_dict.get('To','')}\n📅 {job_dict.get('Date','')} {job_dict.get('DeliveryTime','')}\n👷 By {operator_name} {now_hk().strftime('%H:%M HKT')}\n📎 PDF 已附上"
        ok, info = send_whatsapp_pdf(ULTRAMSG_GROUP_ID, job_dict, msg, filename=f"{job_dict.get('JobID','Order')}.pdf")
        if not ok: st.error(f"WhatsApp 通知失敗: {info[:300]}")
        return ok, info
    except Exception as e:
        st.error(f"WhatsApp 通知失敗: {e}")
        return False, str(e)

def notify_bulk_orders(count, sample_jobs, operator_name=""):
    try:
        lines = "\n".join([f"- {j.get('JobID','')} {j.get('Client','')}" for j in sample_jobs[:5]])
        msg = f"📦{count} 單 By {operator_name}\n{lines}\n{'+'+str(count-5)+'單...' if count>5 else ''} {now_hk().strftime('%H:%M HKT')}\n📎 PDF 已附上 (共 {count} 張單)"
        ok, info = send_whatsapp_pdf(ULTRAMSG_GROUP_ID, sample_jobs, msg, filename=f"TMS_Orders_{now_hk().strftime('%m%d_%H%M')}_{count}orders.pdf")
        if not ok: st.error(f"WhatsApp 通知失敗: {info[:300]}")
        return ok, info
    except Exception as e:
        st.error(f"WhatsApp 通知失敗: {e}")
        return False, str(e)

def notify_claim(jid, driver, client=""):
    try:
        ok, info = send_whatsapp_to_ops(f"🚚{driver} 已接單 {jid} | {client} | {now_hk().strftime('%H:%M HKT')}")
        if not ok: st.error(f"WhatsApp 通知失敗: {info[:300]}")
    except Exception as e:
        st.error(f"WhatsApp 通知失敗: {e}")

def notify_delivered(jid, driver, client="", pod_count=0):
    try:
        ok, info = send_whatsapp_to_ops(f"✅{jid} | {client} | 司機:{driver} | POD:{pod_count}張 | {now_hk().strftime('%H:%M HKT')}")
        if not ok: st.error(f"WhatsApp 通知失敗: {info[:300]}")
    except Exception as e:
        st.error(f"WhatsApp 通知失敗: {e}")

def notify_expense(jid, driver, client, fee_dict, total):
    try:
        parts = " ".join([f"{k}:${v:.0f}" for k,v in fee_dict.items() if v>0.01])
        ok, info = send_whatsapp_to_ops(f"💰雜費 {jid} | {client} | 司機:{driver} | {parts} 合計:${total:.0f} | {now_hk().strftime('%H:%M HKT')}")
        if not ok: st.error(f"WhatsApp 通知失敗: {info[:300]}")
    except Exception as e:
        st.error(f"WhatsApp 通知失敗: {e}")

def notify_order_edited(jid, client, operator_name, changed_fields, job_dict=None):
    try:
        ch = "、".join(changed_fields) if changed_fields else "內容"
        msg = f"✏️ Order 已修改 {jid} | {client} | 改咗: {ch} | 由 {operator_name} 改 | {now_hk().strftime('%H:%M HKT')}\n司機請睇最新地址 / 時間，唔好照舊單去。\n📎 最新版 PDF 已附上"
        send_job = job_dict
        if send_job is None:
            try:
                _df = load_df("Jobs")
                if not _df.empty:
                    _m = _df[_df["JobID"].astype(str).str.strip() == str(jid).strip()]
                    if not _m.empty:
                        send_job = _m.iloc[0].to_dict()
            except Exception:
                send_job = None
        if send_job:
            ok, info = send_whatsapp_pdf(ULTRAMSG_GROUP_ID, send_job, msg, filename=f"{jid}_Updated.pdf")
        else:
            ok, info = send_whatsapp_to_ops(msg)
        if not ok: st.error(f"WhatsApp 通知失敗: {info[:300]}")
    except Exception as e:
        st.error(f"WhatsApp 通知失敗: {e}")

def parse_company_export_template(file):
    df = pd.read_excel(file, sheet_name=0, header=0, dtype=str).fillna("")
    df.columns = [str(c).strip() for c in df.columns]
    if "要貨單號" in df.columns:
        df = df[~df["要貨單號"].astype(str).str.contains("合計|總計", na=False)]
        df = df[df["要貨單號"].astype(str).str.strip()!=""]
    grouped = []
    if "要貨單號" not in df.columns:
        return df
    for order_no, group in df.groupby("要貨單號", sort=False):
        first = group.iloc[0].to_dict()
        cargo_lines = [str(r.get("商品編碼","")).strip() for _, r in group.iterrows() if str(r.get("商品編碼","")).strip()]
        merged = {"商戶類型": first.get("商戶類型",""), "商戶名稱": first.get("商戶名稱",""), "發貨倉庫": first.get("發貨倉庫",""), "發貨人": first.get("發貨人",""), "發貨聯絡電話": first.get("發貨聯絡電話",""), "接貨時間": first.get("接貨時間",""), "收貨地址": first.get("收貨地址",""), "收貨人": first.get("收貨人",""), "聯係電話": first.get("聯係電話",""), "送貨日期": first.get("送貨日期",""), "要貨單號": order_no, "創建日期": first.get("創建日期",""), "整單備注": first.get("整單備注",""), "CargoDetail": "\n".join(cargo_lines), "商品明細數": len(group), "InternalNo": order_no, "Client": str(first.get("商戶名稱","")).strip(), "From": str(first.get("發貨倉庫","")).strip(), "To": str(first.get("收貨地址","")).strip(), "Date": str(first.get("送貨日期","")).split(" ")[0] if first.get("送貨日期") else str(today_hk())}
        grouped.append(merged)
    return pd.DataFrame(grouped)

def generate_and_send_daily_excel():
    df_jobs = load_df("Jobs")
    if df_jobs.empty:
        send_ultramsg_message(ULTRAMSG_GROUP_ID, f"📦 TMS每日提醒 {now_hk().strftime('%Y-%m-%d')} 未來兩日無Order")
        return False, "無Jobs"
    date_col = None
    for c in ["Date","送貨日期","DeliveryDate"]:
        if c in df_jobs.columns:
            date_col = c; break
    if not date_col:
        return False, "無Date欄"
    df_jobs[date_col] = pd.to_datetime(df_jobs[date_col], errors="coerce")
    tomorrow = today_hk() + datetime.timedelta(days=1)
    day_after = tomorrow + datetime.timedelta(days=1)
    filtered = df_jobs[df_jobs[date_col].dt.date.isin([tomorrow, day_after])]
    if filtered.empty:
        send_ultramsg_message(ULTRAMSG_GROUP_ID, f"📦 TMS每日提醒 {now_hk().strftime('%Y-%m-%d')} 聽日 {tomorrow} 同後日 {day_after} 無Order")
        return True, f"無單已發文字 {tomorrow}~{day_after}"
    out_path = f"/tmp/TMS_Orders_{tomorrow}_to_{day_after}.xlsx"
    export_cols = [c for c in ["InternalNo","JobID","Date","Client","Zone","From","To","CargoDetail","DeliveryTime","Notes"] if c in filtered.columns]
    filtered[export_cols].to_excel(out_path, index=False)
    caption = f"📦 TMS每日提醒 {now_hk().strftime('%Y-%m-%d %H:%M HKT')}\n聽日 {tomorrow} 同後日 {day_after} 共有 {len(filtered)} 張單"
    ok, info = send_ultramsg_document(ULTRAMSG_GROUP_ID, out_path, caption)
    return ok, info

def get_last_daily_log():
    try:
        df = load_df("DailyLog")
        if df.empty or "Date" not in df.columns:
            return None
        df = df[df["Date"].astype(str).str.strip()!=""]
        if df.empty: return None
        return str(df.iloc[-1]["Date"]).strip()
    except:
        return None

def write_daily_log(status):
    try:
        sh = get_sh()
        try:
            ws = sh.worksheet("DailyLog")
        except:
            ws = sh.add_worksheet(title="DailyLog", rows=1000, cols=10)
            ws.update('A1', [["Date","Time_HKT","Status","Detail","TriggeredBy"]])
        ws.append_row([str(today_hk()), now_hk().strftime("%H:%M:%S"), status, str(now_hk()), "manual-tms.py"], value_input_option='USER_ENTERED')
        st.cache_data.clear()
    except Exception as e:
        print(f"DailyLog write fail {e}")

def check_and_auto_send_daily():
    return

def update_job_in_sheet(jid, new_vals, old_row_dict):
    try:
        ws = get_sh().worksheet("Jobs")
        headers = [h.strip() for h in ws.row_values(1)]
        if "JobID" not in headers:
            return False, "Jobs 冇 JobID 欄"
        cell = ws.find(str(jid).strip())
        if not cell:
            return False, f"搵唔到 {jid}"
        row_no = cell.row
        changed = []
        for col_name, new_v in new_vals.items():
            if col_name not in headers:
                continue
            old_v = str(old_row_dict.get(col_name, ""))
            if str(new_v) != old_v:
                changed.append(col_name)
                ws.update_cell(row_no, headers.index(col_name)+1, str(new_v))
        try:
            if changed and "Notes" in headers:
                old_notes = str(old_row_dict.get("Notes", "") or "")
                add = f"[修改 {now_hk().strftime('%m/%d %H:%M')} by {st.session_state.get('user', {}).get('username','')}: 改咗 {','.join(changed)}]"
                ws.update_cell(row_no, headers.index("Notes")+1, (old_notes + " " + add).strip())
        except:
            pass
        st.cache_data.clear()
        return True, changed
    except Exception as e:
        return False, str(e)

def set_job_delivered(jid):
    try:
        ws = get_sh().worksheet("Jobs")
        headers = [h.strip() for h in ws.row_values(1)]
        if "JobID" not in headers: return False
        jid_col = headers.index("JobID") + 1
        status_idx = [i for i,h in enumerate(headers) if h=="Status"]
        if not status_idx: return False
        status_col = status_idx[-1] + 1
        pod_col = headers.index("PodTime_HKT")+1 if "PodTime_HKT" in headers else None
        all_jids = ws.col_values(jid_col)
        for r_idx, v in enumerate(all_jids[1:], start=2):
            if str(v).strip() == str(jid).strip():
                ws.update_cell(r_idx, status_col, "Delivered")
                if pod_col:
                    ws.update_cell(r_idx, pod_col, now_hk().strftime("%Y-%m-%d %H:%M:%S HKT"))
                st.cache_data.clear()
                return True
        return False
    except Exception as e:
        print(f"set_job_delivered fail {e}")
        return False

def compress_pod_for_sheet(uploaded_file):
    try:
        img = Image.open(io.BytesIO(uploaded_file.getvalue()))
        img = ImageOps.exif_transpose(img).convert("RGB")
        for max_side, quality in [(800, 50), (600, 40), (500, 35), (400, 30), (350, 25), (300, 20)]:
            buf = io.BytesIO()
            tmp = img.copy()
            tmp.thumbnail((max_side, max_side), Image.LANCZOS)
            tmp.save(buf, format="JPEG", quality=quality, optimize=True)
            fb = buf.getvalue()
            b64 = base64.b64encode(fb).decode()
            if len(b64) < 49000:
                return fb, b64
        return None, ""
    except Exception as e:
        print(f"compress for sheet fail {e}")
        return None, ""

@st.cache_resource
def get_client():
    scopes = ["https://www.googleapis.com/auth/spreadsheets","https://www.googleapis.com/auth/drive"]
    creds = Credentials.from_service_account_info(get_gcp_info(), scopes=scopes)
    return gspread.authorize(creds)
def get_sh():
    return get_client().open_by_key(st.secrets["connections"]["gsheets"]["spreadsheet"])
@st.cache_data(ttl=30)
def load_df(tab):
    try:
        ws=get_sh().worksheet(tab)
        vals=ws.get_all_values()
        if len(vals)<1:
            return pd.DataFrame()
        headers=[h.strip() for h in vals[0]]
        clean=[]
        for i,h in enumerate(headers):
            if h=="": h=f"COL_{i}"
            if h in clean: h=f"{h}_{i}"
            clean.append(h)
        rows=[]
        for r in vals[1:]:
            if any(str(c).strip()!="" for c in r):
                if len(r)<len(clean): r=r+[""]*(len(clean)-len(r))
                rows.append(r[:len(clean)])
        return pd.DataFrame(rows, columns=clean)
    except:
        return pd.DataFrame()

def append_row_safe(tab,row):
    try:
        safe_row=[]
        for c in row:
            s=str(c)
            if len(s) > 49000: s = s[:49000]
            safe_row.append(s)
        get_sh().worksheet(tab).append_rows([safe_row], value_input_option='USER_ENTERED')
        st.cache_data.clear()
        return True
    except Exception as e:
        msg=str(e)
        if "429" in msg or "Quota" in msg:
            time.sleep(2.5)
            try:
                get_sh().worksheet(tab).append_rows([safe_row], value_input_option='USER_ENTERED')
                st.cache_data.clear()
                return True
            except Exception as e2:
                st.error(f"寫入 {tab} 失敗(重試後): {e2}")
                return False
        st.error(f"寫入 {tab} 失敗: {e}")
        return False

def append_row(tab,row):
    return append_row_safe(tab,row)
def append_row_by_header(tab, data_dict):
    ws=get_sh().worksheet(tab)
    headers=[h.strip() for h in ws.row_values(1)]
    row=[""]*len(headers)
    for k,v in data_dict.items():
        if k in headers:
            row[headers.index(k)]=str(v)
    return append_row_safe(tab,row)

def sync_order_costs_sheet():
    try:
        df_jobs=load_df("Jobs")
        df_exp=load_df("Expenses")
        if df_jobs.empty: return 0
        df_cost=df_jobs.copy()
        df_cost["TotalExpense"]=0
        for fee in NEW_FEES: df_cost[fee]=0
        if not df_exp.empty and "JobID" in df_exp.columns:
            df_exp["Amount_num"]=pd.to_numeric(df_exp["Amount"], errors="coerce").fillna(0)
            total_map=df_exp.groupby("JobID")["Amount_num"].sum().to_dict()
            df_cost["TotalExpense"]=df_cost["JobID"].map(total_map).fillna(0)
            if "Type" in df_exp.columns:
                pivot=df_exp.pivot_table(index="JobID", columns="Type", values="Amount_num", aggfunc="sum", fill_value=0)
                for fee in NEW_FEES:
                    if fee in pivot.columns:
                        df_cost[fee]=df_cost["JobID"].map(pivot[fee].to_dict()).fillna(0)
        headers=["InternalNo","JobID","Date","Client","Zone","From","From_Contact","From_Phone","PickupTime","To","To_Contact","To_Phone","DeliveryTime","CargoDetail","Status","Driver"]+NEW_FEES+["TotalExpense","LastSync_HKT"]
        df_cost["LastSync_HKT"]=now_hk().strftime("%Y-%m-%d %H:%M:%S HKT")
        for h in headers:
            if h not in df_cost.columns: df_cost[h]=""
        ws=get_sh().worksheet("OrderCosts")
        ws.clear()
        ws.update('A1',[headers])
        if not df_cost.empty:
            rows=[[str(r.get(h,"")) for h in headers] for _,r in df_cost.sort_values(by="JobID",ascending=False).iterrows()]
            for i in range(0,len(rows),100):
                ws.append_rows(rows[i:i+100], value_input_option='USER_ENTERED')
                time.sleep(0.5)
        st.cache_data.clear()
        return len(df_cost)
    except Exception as e:
        st.error(f"OrderCosts同步失敗: {e}")
        return 0

def ensure_sheets():
    sh=get_sh()
    existing=[ws.title for ws in sh.worksheets()]
    def add(t,h,d=None):
        if t not in existing:
            ws=sh.add_worksheet(title=t, rows=3000, cols=40)
            ws.update('A1',[h])
            if d: ws.append_rows(d, value_input_option='USER_ENTERED')
    add("Users",["username","password","name","role"],[["admin","admin123","Admin","admin"],["阿傑","123","阿傑","driver"],["John","John123","John","driver"],["Mo","Mo123","Mo","driver"],["op01","op01","OP01","op"],["Kit","Kit123","Kit","driver"],["Felix","Felix123","Felix Kwok","driver"]])
    add("Jobs",["InternalNo","JobID","Date","Client","Zone","From","From_Contact","From_Phone","PickupTime","To","To_Contact","To_Phone","DeliveryTime","Driver","Status","CargoDetail","InternalNo","Notes","CreatedBy","CreatedAt_HKT","PodTime_HKT"])
    add("PODs",["POD_ID","JobID","FileName","Size","Base64_Image","CreatedBy","CreatedAt_HKT","PodTime_HKT"])
    add("Expenses",["ExpenseID","Date","JobID","Driver","Type","Amount","Remark","CreatedAt_HKT"])
    add("OrderCosts",["InternalNo","JobID","Date","Client","Zone","From","From_Contact","From_Phone","PickupTime","To","To_Contact","To_Phone","DeliveryTime","CargoDetail","Status","Driver","隧道費","登記費","停車費","交倉附加費","其他","TotalExpense","LastSync_HKT"])
    add("DailyLog",["Date","Time_HKT","Status","Detail","TriggeredBy"])

def printable_order_html(job):
    jid = job.get('JobID',''); internal = job.get('InternalNo',''); client = job.get('Client',''); zone = job.get('Zone','')
    from_addr = job.get('From',''); from_contact = job.get('From_Contact',''); from_phone = job.get('From_Phone',''); pickup = job.get('PickupTime','')
    to_addr = job.get('To',''); to_contact = job.get('To_Contact',''); to_phone = job.get('To_Phone',''); delivery = job.get('DeliveryTime','')
    cargo = job.get('CargoDetail',''); notes = job.get('Notes','') or ""; date_str = job.get('Date','')
    expected = f"{date_str} {pickup}-{delivery}".strip() or delivery or pickup or date_str
    cargo_html = str(cargo).replace('\n','<br>') if cargo else ""
    qr_url = make_qr_img_tag(jid, size=220)
    return f"""<html><head><meta charset="utf-8"><title>Printable - {jid}</title><style>@media print {{.no-print {{ display:none; }} @page {{ margin:10mm; }} }} body{{font-family: "Microsoft JhengHei", Arial, sans-serif; font-size:13px;}}.page{{border:2px solid #000; max-width:830px; margin:10px auto; padding:18px 22px;}} h1{{text-align:center; font-size:22px; margin:5px 0 8px 0;}}.subtitle{{text-align:center; font-size:12px; margin-bottom:12px; border-bottom:1px solid #999; padding-bottom:8px;}} table{{width:100%; border-collapse:collapse; margin:6px 0;}} td{{border:1px solid #000; padding:6px 8px;}}.label{{background:#f2f2f2; width:110px; font-weight:bold;}}.label2{{background:#f2f2f2; width:55px; font-weight:bold; text-align:center;}}.section{{font-size:15px; font-weight:bold; margin:14px 0 4px 0;}}.sign{{margin-top:18px; display:flex; justify-content:space-between; font-size:12px;}}.hint{{text-align:center; font-size:11px; color:#666; margin-top:10px;}}.top-row{{display:flex; justify-content:space-between; align-items:flex-start; gap:12px;}}.top-left{{flex:1;}}.qr-box{{text-align:center; flex-shrink:0;}}.qr-box img{{width:140px; height:140px; border:1px solid #000;}}.qr-box div{{font-size:10px; font-weight:bold; margin-top:2px; line-height:1.3;}}</style></head><body><div class="page"><div class="top-row"><div class="top-left"><h1 style="text-align:left; margin:0;">🚚 運輸訂單 Transport Order</h1><div style="font-size:12px; margin-top:6px;">JobID: {jid}<br>Internal: {internal}<br>預計: {expected}</div></div><div class="qr-box"><img src="{qr_url}"><div>Scan 入單 / POD<br>{jid}</div></div></div><table><tr><td class="label">客戶 Client</td><td>{client}</td><td class="label2">Zone</td><td style="width:130px;">{zone}</td></tr></table><div class="section">📦 起點 Pickup</div><table><tr><td class="label">地址 From</td><td colspan="3">{from_addr}</td></tr><tr><td class="label">聯絡人</td><td>{from_contact}</td><td class="label2">電話</td><td style="width:150px;">{from_phone}</td></tr><tr><td class="label">提貨時間</td><td colspan="3">{pickup}</td></tr></table><div class="section">🏁 終點 Delivery</div><table><tr><td class="label">地址 To</td><td colspan="3">{to_addr}</td></tr><tr><td class="label">聯絡人</td><td>{to_contact}</td><td class="label2">電話</td><td style="width:150px;">{to_phone}</td></tr><tr><td class="label">送貨時間</td><td colspan="3">{delivery}</td></tr></table><div class="section">📋 貨物資料 Cargo</div><table><tr><td class="label">詳細明細</td><td>{cargo_html}</td></tr><tr><td class="label">備註</td><td>{notes}</td></tr></table><div class="sign"><div>司機簽收: __________________</div><div>客戶簽收: __________________</div><div>日期: {date_str}</div></div></div><div class="hint no-print"><button onclick="window.print()" style="margin-top:10px; padding:10px 22px; font-size:15px;">🖨️ 打印 / Save as PDF</button></div></body></html>"""
def format_job_option(row):
    jid=str(row.get("JobID","")); client=str(row.get("Client",""))[:15]; internal=str(row.get("InternalNo","")); date=str(row.get("Date",""))[:10]; delivery=str(row.get("DeliveryTime",""))
    return f"{jid} | {client} | {internal} | {date} {delivery}".strip()

def get_pool_jobs(df):
    if df.empty:
        return df
    if "Driver" not in df.columns or "Status" not in df.columns:
        return df.iloc[0:0]
    drv = df["Driver"].astype(str).str.strip().str.lower()
    stt = df["Status"].astype(str).str.strip().str.upper()
    mask = (drv == "") | (drv == "nan") | (drv == "none")
    mask = mask & stt.isin(["PENDING", "", "NAN", "NONE"])
    return df[mask].copy()

def get_pod_search_df(df_jobs_all, role, operator, op_name, qr_job, show_all):
    if df_jobs_all.empty:
        return df_jobs_all
    df = df_jobs_all.copy()
    if "Status" in df.columns:
        stt = df["Status"].astype(str).str.strip().str.upper()
        df = df[~stt.isin(["CANCELLED", "CANCEL"])]
    if role == "driver" and not show_all:
        if "Driver" in df.columns:
            drv = df["Driver"].astype(str).str.strip().str.lower()
            mask = (drv == "") | (drv == "nan") | (drv == "none") | (drv == operator.strip().lower()) | (drv == op_name.strip().lower())
            if qr_job:
                mask = mask | (df["JobID"].astype(str).str.strip() == qr_job)
            df = df[mask]
    if qr_job and not df.empty:
        df = pd.concat([df[df["JobID"].astype(str).str.strip()==qr_job], df[df["JobID"].astype(str).str.strip()!=qr_job]])
    return df

def filter_pod_by_date(df_in, pod_date):
    if df_in.empty or pod_date is None:
        return df_in
    try:
        parsed = pd.to_datetime(df_in["Date"], errors="coerce").dt.date
        return df_in[parsed == pod_date].copy()
    except Exception:
        return df_in

# ===== V61 POD 日期 Filter 用 on_click，唔直接改 Widget Key =====
def _v61_set_pod_date(d):
    st.session_state["v61_pod_date_filter"] = d
def _v61_sync_pod_date_from_widget():
    # 用戶手打 / 手揀日期盒嗰陣，同步返去獨立變數
    if "v61_pod_date_widget" in st.session_state:
        st.session_state["v61_pod_date_filter"] = st.session_state["v61_pod_date_widget"]

if st.query_params.get("auto_daily") == "1":
    ok, info = generate_and_send_daily_excel()
    write_daily_log(f"MANUAL auto_daily=1 {'OK' if ok else 'FAIL'} {info[:120]}")
    st.success(f"手動每日提醒已執行 (auto_daily=1): {info}")
    st.stop()

if "user" not in st.session_state:
    st.session_state.user=None
if not st.session_state.user:
    st.title("TMS V61 登入")
    df_u=load_df("Users")
    u=st.text_input("用戶名")
    p=st.text_input("密碼",type="password")
    if st.button("登入",type="primary",key="v53_login"):
        m=df_u[(df_u["username"].astype(str).str.strip()==u.strip()) & (df_u["password"].astype(str).str.strip()==p.strip())]
        if not m.empty:
            st.session_state.user=m.iloc[0].to_dict()
            st.rerun()
        else:
            st.error("帳號錯")
    st.stop()
ensure_sheets()
user=st.session_state.user
role=str(user.get("role","driver")).lower()
operator=user.get("username","")
op_name=user.get("name","")
qr_job = ""
try:
    qr_job = str(st.query_params.get("job", "") or "").strip()
    if qr_job and "JOB-" in qr_job.upper():
        _m = re.search(r"JOB-[A-Z0-9\-]+", qr_job.upper())
        if _m: qr_job = _m.group(0)
except:
    qr_job = ""
if qr_job:
    st.session_state["qr_job"] = qr_job
qr_job = st.session_state.get("qr_job", "")
st.sidebar.title(f"👤 {op_name} ({role})")
st.sidebar.write(f"🔥 **V61**")
if qr_job:
    st.sidebar.success(f"📷 QR 已認到：{qr_job}")
    if st.sidebar.button("❌ 清除 QR 單", key="v53_clear_qr"):
        st.session_state["qr_job"] = ""
        st.query_params.clear()
        st.rerun()
last_log = get_last_daily_log()
if last_log:
    st.sidebar.caption(f"上次自動發送: {last_log}")
else:
    st.sidebar.caption("今日未自動發送 (17:00 HKT, 由 app.py 負責)")
if st.sidebar.button("登出",key="v53_logout"):
    st.session_state.user=None
    st.cache_data.clear()
    st.rerun()
if st.sidebar.button("🔄 同步OrderCosts",key="v53_sync"):
    cnt=sync_order_costs_sheet()
    st.sidebar.success(f"已同步 {cnt} 單")
if st.sidebar.button("🔍 測試WhatsApp Group",key="v53_test_wa"):
    test_msg = f"[V61測試]{now_hk().strftime('%m/%d %H:%M')} by {operator}"
    ok, info = send_whatsapp_to_ops(test_msg)
    if ok: st.sidebar.success(f"✅ 已發送: {info[:200]}")
    else: st.sidebar.error(f"❌ 失敗: {info[:300]}")
if st.sidebar.button("📦 測試每日Excel (手動, 唔會自動 Send)",key="v53_test_daily_excel"):
    with st.spinner("生成緊..."):
        ok, info = generate_and_send_daily_excel()
        if ok:
            st.sidebar.success(f"✅ {info} (手動)")
            write_daily_log(f"MANUAL OK {info[:100]}")
        else:
            st.sidebar.warning(f"失敗 {info}")

if role=="admin":
    tabs=st.tabs(["📊 Pro Dashboard","📋 任務管理","📤 上傳Order","📸 上傳POD","💰 雜費","💵 每單費用","📥 下載POD"])
elif role=="op":
    tabs=st.tabs(["📊 Pro Dashboard","📋 任務管理","📤 上傳Order","📸 上傳POD","💰 雜費","💵 每單費用","📥 下載POD"])
else:
    tabs=st.tabs(["🟢 可接任務池","🚚 我的任務","📸 上傳POD","💰 雜費","📋 重複打印"])

df_jobs=load_df("Jobs")
df_exp=load_df("Expenses")
df_pods=load_df("PODs")

def get_my_jobs(df):
    if df.empty: return df
    if "Driver" not in df.columns: return df.iloc[0:0]
    drv = df["Driver"].astype(str).str.strip()
    mask = (drv.str.lower() == operator.strip().lower()) | (drv.str.lower() == op_name.strip().lower())
    return df[mask].copy()
def get_my_active_jobs(df):
    my = get_my_jobs(df)
    if my.empty: return my
    if "Status" not in my.columns: return my
    stt = my["Status"].astype(str).str.strip().str.upper()
    active = stt.isin(["ACCEPTED","IN TRANSIT","IN_TRANSIT","IN-TRANSIT","PICKED UP","PICKEDUP","ON THE WAY","ON_THE_WAY","ASSIGNED","PENDING"])
    return my[active].copy()
def get_my_history_jobs(df):
    my = get_my_jobs(df)
    if my.empty: return my
    stt = my["Status"].astype(str).str.strip().str.upper()
    return my[stt.isin(["DELIVERED","COMPLETED","CANCELLED","CANCEL"] )].copy()

with tabs[0]:
    if role=="driver":
        st.subheader("🟢 可接任務池")
        render_qr_scanner("claim", title="📷 Scan 單上面 QR Code 接單")
        if qr_job and not df_jobs.empty:
            qr_row = df_jobs[df_jobs["JobID"].astype(str).str.strip() == qr_job]
            if not qr_row.empty:
                r = qr_row.iloc[0]
                st.success(f"📷 QR 認到 {qr_job}，已經幫你搵到喇，唔使再打字搵。")
                with st.container(border=True):
                    st.markdown(f"**{r.get('JobID','')}** | {r.get('Client','')} | {r.get('Date','')} {r.get('DeliveryTime','')} | Status: {r.get('Status','')} | Driver: {r.get('Driver','')}")
                    st.caption(f"{r.get('From','')} -> {r.get('To','')} | Internal: {r.get('InternalNo','')}")
                    st.write(f"📦 {str(r.get('CargoDetail',''))[:200]}")
                    if str(r.get('Status','')).strip().upper() == "PENDING" and not str(r.get('Driver','')).strip():
                        if st.button(f"🟢 搶呢張 QR 單 {qr_job}", key=f"v53_claim_qr_{qr_job}", type="primary"):
                            ws=get_sh().worksheet("Jobs")
                            headers=[h.strip() for h in ws.row_values(1)]
                            cell=ws.find(qr_job)
                            if cell:
                                if "Driver" in headers: ws.update_cell(cell.row, headers.index("Driver")+1, operator)
                                if "Status" in headers: ws.update_cell(cell.row, headers.index("Status")+1, "Accepted")
                                st.cache_data.clear()
                                notify_claim(qr_job, operator, r.get('Client',''))
                                st.success(f"已搶 {qr_job}")
                                st.rerun()
                    else:
                        st.info("呢張單已經有人接咗 / 唔係 Pending，請去「上傳POD」嗰頁，嗰度已經幫你揀好咗呢張單。")
                st.divider()
            else:
                st.warning(f"QR 嗰張 {qr_job} 搵唔到，可能 JobID 打錯咗，請試下下面搜尋。")
        df_pool = get_pool_jobs(df_jobs)
        st.caption(f"而家有 {len(df_pool)} 張可接單 (Driver 空白 + Status Pending)。如果見唔到某張，請用下面搜尋打客戶名 / JobID。")
        if df_pool.empty:
            st.info("暫無可接")
        else:
            pool_search = st.text_input("🔍 搜尋可接單 (打 Gucci / JobID / 地址)", placeholder="例如：Gucci、JOB-1104、Times Square...", key="v53_pool_search")
            df_pool_show = df_pool.copy()
            if pool_search.strip():
                s = pool_search.strip().lower()
                mask = df_pool_show.apply(lambda r: s in str(r.get("JobID","")).lower() or s in str(r.get("Client","")).lower() or s in str(r.get("To","")).lower() or s in str(r.get("InternalNo","")).lower() or s in str(r.get("From","")).lower(), axis=1)
                df_pool_show = df_pool_show[mask]
                if df_pool_show.empty:
                    st.warning(f"搵唔到包含「{pool_search}」嘅可接單。呢張單可能已經俾人搶咗 (Driver 已填)，或者 Status 唔係 Pending，請去 Sheet 睇 N / O 欄。")
                else:
                    st.success(f"搵到 {len(df_pool_show)} 張")
            for idx,row in df_pool_show.sort_values(by="JobID",ascending=False).iterrows():
                jid=row.get("JobID","")
                with st.container(border=True):
                    st.markdown(f"**{jid}** | {row.get('Client','')} | {row.get('Date','')} {row.get('DeliveryTime','')}")
                    st.caption(f"{row.get('From','')} -> {row.get('To','')} | Internal: {row.get('InternalNo','')}")
                    if st.button("🟢 搶此單",key=f"v53_claim_{jid}_{idx}",type="primary"):
                        ws=get_sh().worksheet("Jobs")
                        headers=[h.strip() for h in ws.row_values(1)]
                        cell=ws.find(jid)
                        if cell:
                            if "Driver" in headers: ws.update_cell(cell.row, headers.index("Driver")+1, operator)
                            if "Status" in headers: ws.update_cell(cell.row, headers.index("Status")+1, "Accepted")
                            st.cache_data.clear()
                            notify_claim(jid, operator, row.get('Client',''))
                            st.success(f"已搶 {jid}，已通知WhatsApp")
                            st.rerun()
    else:
        st.markdown("### 🚚 LogiTrack HK | Pro Dashboard V61")
        st.caption(f"Updated just now • Last sync: {now_hk().strftime('%H:%M HKT')} • Data as of {today_hk()} | ✅ 即時WhatsApp已啟用")
        if df_jobs.empty:
            st.info("暫無Jobs數據")
        else:
            df_jobs["Date_parsed"] = pd.to_datetime(df_jobs["Date"], errors="coerce")
            df_jobs["Status_clean"] = df_jobs["Status"].astype(str).str.strip().str.title()
            df_pods["JobID"] = df_pods["JobID"].astype(str).str.strip() if not df_pods.empty else ""
            df_jobs["JobID"] = df_jobs["JobID"].astype(str).str.strip()
            today_count = len(df_jobs[df_jobs["Date_parsed"].dt.date == today_hk()])
            pending_count = len(df_jobs[df_jobs["Status_clean"].str.upper()=="PENDING"])
            in_transit_count = len(df_jobs[df_jobs["Status_clean"].str.upper().isin(["ACCEPTED","IN TRANSIT","IN_TRANSIT"])])
            delivered_count = len(df_jobs[df_jobs["Status_clean"].str.upper()=="DELIVERED"])
            total_jobs = len(df_jobs)
            pod_rate = (len(df_pods["JobID"].unique()) / delivered_count * 100) if delivered_count>0 else 0
            k1,k2,k3,k4,k5 = st.columns(5)
            with k1: st.metric("📅 Total Today", today_count)
            with k2: st.metric("⏰ Pending", pending_count)
            with k3: st.metric("🚚 In Transit", in_transit_count)
            with k4: st.metric("✅ Delivered", delivered_count)
            with k5: st.metric("📸 POD Rate", f"{pod_rate:.1f}%")
            st.write("")
            c_left, c_right = st.columns([2,1])
            with c_left:
                st.markdown("**📈 Daily Deliveries - Last 7 Days**")
                last7 = [(today_hk() - datetime.timedelta(days=i)) for i in range(6,-1,-1)]
                daily_counts = []
                for d in last7:
                    daily_counts.append({"Date": d.strftime("%m/%d"), "Orders": len(df_jobs[df_jobs["Date_parsed"].dt.date == d])})
                st.bar_chart(pd.DataFrame(daily_counts), x="Date", y="Orders", height=280)
                st.markdown("**🏆 司機排行榜**")
                if not df_jobs.empty and "Driver" in df_jobs.columns:
                    df_delivered = df_jobs[df_jobs["Status_clean"].str.upper()=="DELIVERED"]
                    if not df_delivered.empty:
                        leaderboard = df_delivered["Driver"].value_counts().reset_index()
                        leaderboard.columns = ["Driver","Delivered"]
                        st.dataframe(leaderboard.head(10), use_container_width=True, height=260)
                    else:
                        st.info("本月暫無Delivered")
            with c_right:
                st.markdown("**🗺️ Zone Distribution**")
                if "Zone" in df_jobs.columns and not df_jobs["Zone"].dropna().empty:
                    st.bar_chart(df_jobs["Zone"].value_counts(), height=200)
                st.markdown("**⚠️ POD未上傳清單**")
                if not df_jobs.empty and not df_pods.empty:
                    delivered_jobs = set(df_jobs[df_jobs["Status_clean"].str.upper()=="DELIVERED"]["JobID"].astype(str))
                    pod_jobs = set(df_pods["JobID"].astype(str))
                    missing = delivered_jobs - pod_jobs
                    if missing:
                        st.dataframe(df_jobs[df_jobs["JobID"].isin(missing)][["JobID","Client","Date","Driver","To"]].head(10), use_container_width=True, height=200)
            st.markdown("**📋 Recent Jobs**")
            st.dataframe(df_jobs.sort_values(by="Date_parsed", ascending=False).head(10)[["JobID","Client","Zone","Status","Driver","Date","To"]], use_container_width=True, height=320)

if role in ["admin","op"]:
    with tabs[1]:
        st.subheader("📋 任務管理 + 打印 + 修改")
        st.caption("✏️ 修改：只有 admin / op 先改到。Delivered 咗嘅單唔俾改。改完會自動通知 VIP Group。")
        if qr_job and not df_jobs.empty:
            st.info(f"📷 QR 認到 {qr_job}，下面嗰張就係嗰張單。")
        if df_jobs.empty:
            st.info("無任務")
        else:
            c_search, c_status, c_date, c_clear = st.columns([3, 1.2, 1.2, 0.8])
            with c_search:
                mgmt_search = st.text_input("🔍 搜尋任務", placeholder="例如：JOB-1117、Gucci、Times Square、司機名、InternalNo...", key="v54_mgmt_search")
            with c_status:
                mgmt_status = st.selectbox("狀態", ["全部狀態", "Pending", "Accepted", "In Transit", "Delivered", "Cancelled"], key="v54_mgmt_status")
            with c_date:
                mgmt_date = st.date_input("日期 (唔揀 = 全部)", value=None, key="v54_mgmt_date")
            with c_clear:
                st.write("")
                if st.button("❌ 清除", key="v54_mgmt_clear", use_container_width=True):
                    st.session_state["v54_mgmt_search"] = ""
                    st.session_state["v54_mgmt_status"] = "全部狀態"
                    st.session_state["v54_mgmt_date"] = None
                    st.rerun()
            df_sorted = df_jobs.sort_values(by="JobID",ascending=False)
            if mgmt_search.strip():
                s = mgmt_search.strip().lower()
                mask = df_sorted.apply(lambda r: s in str(r.get("JobID","")).lower() or s in str(r.get("Client","")).lower() or s in str(r.get("From","")).lower() or s in str(r.get("To","")).lower() or s in str(r.get("InternalNo","")).lower() or s in str(r.get("Driver","")).lower() or s in str(r.get("Status","")).lower() or s in str(r.get("Date","")).lower() or s in str(r.get("CargoDetail","")).lower() or s in str(r.get("Notes","")).lower(), axis=1)
                df_sorted = df_sorted[mask]
            if mgmt_status != "全部狀態":
                df_sorted = df_sorted[df_sorted["Status"].astype(str).str.strip().str.upper() == mgmt_status.upper()]
            if mgmt_date is not None:
                df_sorted = df_sorted[pd.to_datetime(df_sorted["Date"], errors="coerce").dt.date == mgmt_date]
            if mgmt_search.strip() or mgmt_status != "全部狀態" or mgmt_date is not None:
                if df_sorted.empty:
                    st.warning(f"搵唔到符合條件嘅單，請試第二個關鍵字 / 撳 ❌ 清除")
                else:
                    st.success(f"搵到 {len(df_sorted)} 張")
            st.caption(f"顯示 {min(len(df_sorted),500)} / {len(df_sorted)} 張")
            if qr_job:
                df_sorted = pd.concat([df_sorted[df_sorted["JobID"].astype(str).str.strip()==qr_job], df_sorted[df_sorted["JobID"].astype(str).str.strip()!=qr_job]])
            for idx,row in df_sorted.head(500).iterrows():
                jid=row.get("JobID","")
                with st.container(border=True):
                    c1,c2,c3 = st.columns([3,1,1])
                    with c1:
                        st.markdown(f"**{jid}** | {row.get('Client','')} | {row.get('Status','')} | Driver:{row.get('Driver','')}")
                        st.caption(f"{row.get('From','')} -> {row.get('To','')} | 📅 {row.get('Date','')} {row.get('DeliveryTime','')}")
                    with c2:
                        if st.button("🖨️ 打印", key=f"v53_print_{jid}_{idx}"):
                            st.session_state[f"print_{jid}"] = True
                    with c3:
                        if st.button("✏️ 修改", key=f"v53_edit_{jid}_{idx}"):
                            st.session_state[f"edit_{jid}"] = True
                    if st.session_state.get(f"print_{jid}"):
                        st.components.v1.html(printable_order_html(row.to_dict()), height=750, scrolling=True)
                    if st.session_state.get(f"edit_{jid}"):
                        if str(row.get("Status","")).strip().upper() == "DELIVERED":
                            st.warning(f"⚠️ {jid} 已經 Delivered，唔俾喺度改。如真係要改，請去 Google Sheet 直接改，或者開張新單。")
                            if st.button("關閉修改", key=f"v53_edit_close_delivered_{jid}"):
                                st.session_state[f"edit_{jid}"] = False
                                st.rerun()
                        else:
                            st.markdown(f"**✏️ 修改 {jid}** - 改完撳儲存，會寫返去同一行，唔會開新單。")
                            with st.form(f"v53_edit_form_{jid}"):
                                ec1, ec2 = st.columns(2)
                                with ec1:
                                    e_client = st.text_input("客戶", value=str(row.get("Client","")), key=f"e_client_{jid}")
                                    e_zone = st.text_input("Zone", value=str(row.get("Zone","")), key=f"e_zone_{jid}")
                                    e_from = st.text_input("起點", value=str(row.get("From","")), key=f"e_from_{jid}")
                                    e_from_contact = st.text_input("起點聯絡人", value=str(row.get("From_Contact","")), key=f"e_from_c_{jid}")
                                    e_from_phone = st.text_input("起點電話", value=str(row.get("From_Phone","")), key=f"e_from_p_{jid}")
                                    e_pickup = st.text_input("提貨時間", value=str(row.get("PickupTime","")), key=f"e_pickup_{jid}")
                                with ec2:
                                    e_internal = st.text_input("InternalNo", value=str(row.get("InternalNo","")), key=f"e_internal_{jid}")
                                    e_date = st.text_input("日期 (YYYY-MM-DD)", value=str(row.get("Date","")), key=f"e_date_{jid}")
                                    e_to = st.text_input("終點", value=str(row.get("To","")), key=f"e_to_{jid}")
                                    e_to_contact = st.text_input("終點聯絡人", value=str(row.get("To_Contact","")), key=f"e_to_c_{jid}")
                                    e_to_phone = st.text_input("終點電話", value=str(row.get("To_Phone","")), key=f"e_to_p_{jid}")
                                    e_delivery = st.text_input("送貨時間", value=str(row.get("DeliveryTime","")), key=f"e_delivery_{jid}")
                                e_cargo = st.text_area("貨物詳情", value=str(row.get("CargoDetail","")), height=100, key=f"e_cargo_{jid}")
                                e_notes = st.text_input("備註", value=str(row.get("Notes","")), key=f"e_notes_{jid}")
                                e_driver = st.text_input("司機 (留空 = 未派)", value=str(row.get("Driver","")), key=f"e_driver_{jid}")
                                e_status = st.selectbox("狀態", ["Pending","Accepted","In Transit","Delivered","Cancelled"], index=["Pending","Accepted","In Transit","Delivered","Cancelled"].index(str(row.get("Status","Pending")).strip().title()) if str(row.get("Status","Pending")).strip().title() in ["Pending","Accepted","In Transit","Delivered","Cancelled"] else 0, key=f"e_status_{jid}")
                                bc1, bc2 = st.columns(2)
                                with bc1:
                                    do_save = st.form_submit_button("✅ 儲存修改 + 通知 Group", type="primary", use_container_width=True)
                                with bc2:
                                    do_cancel = st.form_submit_button("取消", use_container_width=True)
                                if do_cancel:
                                    st.session_state[f"edit_{jid}"] = False
                                    st.rerun()
                                if do_save:
                                    new_vals = {"Client": e_client, "Zone": e_zone, "From": e_from, "From_Contact": e_from_contact, "From_Phone": e_from_phone, "PickupTime": e_pickup, "InternalNo": e_internal, "Date": e_date, "To": e_to, "To_Contact": e_to_contact, "To_Phone": e_to_phone, "DeliveryTime": e_delivery, "CargoDetail": e_cargo, "Notes": e_notes, "Driver": e_driver, "Status": e_status}
                                    ok_e, changed_e = update_job_in_sheet(jid, new_vals, row.to_dict())
                                    if ok_e:
                                        if changed_e:
                                            _job_for_pdf = dict(row.to_dict()); _job_for_pdf.update(new_vals); _job_for_pdf["JobID"] = jid
                                            notify_order_edited(jid, e_client, operator, changed_e, job_dict=_job_for_pdf)
                                            st.success(f"🎉 已修改 {jid}，改咗：{','.join(changed_e)}，已通知 VIP Group")
                                        else:
                                            st.info("冇嘢改到，唔使通知。")
                                        st.session_state[f"edit_{jid}"] = False
                                        st.cache_data.clear()
                                        st.rerun()
                                    else:
                                        st.error(f"修改失敗：{changed_e}")
    with tabs[2]:
        st.subheader("📤 上傳Order (自動通知WhatsApp)")
        up_file = st.file_uploader("📤 上傳Excel", type=["xlsx"], key="v53_excel_uploader")
        if up_file:
            try:
                df_check = pd.read_excel(up_file, sheet_name=0, header=0, nrows=2)
                is_new_template = "要貨單號" in df_check.columns or "商戶名稱" in df_check.columns
                up_file.seek(0)
                df_up = parse_company_export_template(up_file) if is_new_template else pd.read_excel(up_file, dtype=str).fillna("")
                st.dataframe(df_up.head(20), use_container_width=True)
                if st.button(f"✅ 確認批量建立 {len(df_up)} 單 + 發WhatsApp", type="primary", key="v53_excel_confirm"):
                    created=0; created_list=[]
                    for _, r in df_up.iterrows():
                        client = str(r.get("商戶名稱","") or r.get("Client",""))
                        to_addr = str(r.get("收貨地址","") or r.get("To",""))
                        date_val = str(r.get("送貨日期","") or r.get("Date","") or today_hk())
                        if client.strip()=="" and to_addr.strip()=="":
                            continue
                        jid=f"JOB-{now_hk().strftime('%m%d%H%M')}-{str(uuid.uuid4())[:4].upper()}"
                        data={"InternalNo":str(r.get("InternalNo","") or r.get("要貨單號","")), "JobID":jid, "Date":date_val, "Client":client, "Zone":"", "From":str(r.get("發貨倉庫","") or r.get("From","")), "From_Contact":str(r.get("發貨人","")), "From_Phone":str(r.get("發貨聯絡電話","")), "PickupTime":str(r.get("接貨時間","")), "To":to_addr, "To_Contact":str(r.get("收貨人","")), "To_Phone":str(r.get("聯係電話","")), "DeliveryTime":"", "CargoDetail":str(r.get("CargoDetail","")), "Notes":str(r.get("整單備注","") or r.get("Notes","")), "Status":"Pending", "Driver":"", "CreatedBy":operator, "CreatedAt_HKT":now_hk().strftime("%Y-%m-%d %H:%M:%S HKT")}
                        if append_row_by_header("Jobs", data):
                            created+=1; created_list.append(data)
                    notify_bulk_orders(created, created_list, operator)
                    st.success(f"🎉 批量建立 {created} 單，已自動通知WhatsApp")
            except Exception as e:
                st.error(f"Excel讀取失敗: {e}")
        with st.form("v53_order_form_full"):
            order_date = st.date_input("📅 訂單日期", value=today_hk())
            colA, colB = st.columns(2)
            with colA:
                client=st.text_input("客戶*")
                zone=st.selectbox("Zone", ["", "HKI","KLN","NT","九龍","香港","新界","離島","OTHER"])
                from_loc=st.text_input("起點*")
                from_contact=st.text_input("起點聯絡人")
                from_phone=st.text_input("起點電話")
                pickup_time=st.text_input("提貨時間")
            with colB:
                internal_no=st.text_input("InternalNo*")
                to_loc=st.text_input("終點*")
                to_contact=st.text_input("終點聯絡人")
                to_phone=st.text_input("終點電話")
                delivery_time=st.text_input("送貨時間")
            cargo=st.text_area("貨物詳情*", height=120)
            notes=st.text_input("備註")
            if st.form_submit_button("✅ 建立Order + 發WhatsApp", type="primary", use_container_width=True):
                jid=f"JOB-{now_hk().strftime('%m%d%H%M')}-{str(uuid.uuid4())[:4].upper()}"
                data={"InternalNo":internal_no, "JobID":jid, "Date":str(order_date), "Client":client, "Zone":zone, "From":from_loc, "From_Contact":from_contact, "From_Phone":from_phone, "PickupTime":pickup_time, "To":to_loc, "To_Contact":to_contact, "To_Phone":to_phone, "DeliveryTime":delivery_time, "CargoDetail":cargo, "Notes":notes, "Status":"Pending", "Driver":"", "CreatedBy":operator, "CreatedAt_HKT":now_hk().strftime("%Y-%m-%d %H:%M:%S HKT")}
                if append_row_by_header("Jobs", data):
                    notify_new_order(data, operator)
                    st.success(f"🎉 已建立 {jid}，已通知WhatsApp")

# ===== V61 POD - 用獨立變數 + on_click 修復快捷 Button =====
pod_idx=3 if role in ["admin","op"] else 2
with tabs[pod_idx]:
    st.subheader("📸 上傳POD - 自動通知")
    st.caption("💡 V61 已修：今日 / 聽日 / 昨日 Button 而家會即刻生效，日期盒都會跟住變。")
    render_qr_scanner("pod", title="📷 Scan 單上面 QR Code 上傳POD")
    if qr_job:
        st.success(f"📷 QR 認到 {qr_job}，下面已經幫你揀好咗呢張單，唔使再搵。")
    show_all_pod = False
    if role == "driver":
        show_all_pod = st.checkbox("👀 睇晒全部單 (包括其他司機嘅單)", value=False, key="v61_pod_show_all")
    pod_base = get_pod_search_df(df_jobs, role, operator, op_name, qr_job, show_all_pod)
    if pod_base.empty:
        st.info("暫無可上傳 POD 嘅單")
    else:
        # 初始化獨立 Filter 變數，唔用 Widget 自己個 Key
        if "v61_pod_date_filter" not in st.session_state:
            st.session_state["v61_pod_date_filter"] = None
        # 快捷 Button 用 on_click，喺 Widget 畫出嚟之前就改好個獨立變數
        qc1, qc2, qc3, qc4 = st.columns(4)
        with qc1:
            st.button("📅 今日", key="v61_pod_today", use_container_width=True, on_click=_v61_set_pod_date, args=(today_hk(),))
        with qc2:
            st.button("📅 聽日", key="v61_pod_tmr", use_container_width=True, on_click=_v61_set_pod_date, args=(today_hk() + datetime.timedelta(days=1),))
        with qc3:
            st.button("📅 昨日", key="v61_pod_ytd", use_container_width=True, on_click=_v61_set_pod_date, args=(today_hk() - datetime.timedelta(days=1),))
        with qc4:
            st.button("📅 全部日期", key="v61_pod_all", use_container_width=True, on_click=_v61_set_pod_date, args=(None,))
        # 日期盒：value 嚟自獨立變數，key 同獨立變數分開，唔會打架
        # 用 on_change 將手打嘅值同步返去獨立變數
        c_pod_date, c_pod_clear = st.columns([3, 1])
        with c_pod_date:
            st.date_input("📅 篩選日期 (唔揀 = 睇晒全部)", value=st.session_state.get("v61_pod_date_filter"), key="v61_pod_date_widget", on_change=_v61_sync_pod_date_from_widget)
        with c_pod_clear:
            st.write("")
            st.button("❌ 清除日期", key="v61_pod_clear_date", use_container_width=True, on_click=_v61_set_pod_date, args=(None,))
        # 真正用嚟 Filter 嘅，係獨立變數，唔係 Widget 嗰個 Key
        pod_date = st.session_state.get("v61_pod_date_filter")
        filtered_pool = filter_pod_by_date(pod_base.copy(), pod_date)
        if pod_date is not None:
            if filtered_pool.empty:
                st.warning(f"📅 {pod_date} 呢日冇單可以上 POD，請撳「全部日期」睇返晒。")
            else:
                st.info(f"📅 而家只係睇緊 {pod_date} 嘅單，共 {len(filtered_pool)} 張")
        search = st.text_input("🔍 搜尋 JobID / 客戶 / 地址 / InternalNo / 司機 / 貨物", placeholder="例如：JOB-1117、TSTN、客戶名、InternalNo...", key="v61_pod_search")
        if search.strip():
            s = search.strip().lower()
            def _pod_match(r):
                for c in ["JobID","Client","To","From","InternalNo","Driver","CargoDetail","Notes","Date","Status"]:
                    if s in str(r.get(c,"")).lower():
                        return True
                return False
            filtered_pool = filtered_pool[filtered_pool.apply(_pod_match, axis=1)]
            if filtered_pool.empty:
                st.warning(f"搵唔到包含「{search}」嘅單。試下打少啲字，或者撳返「全部日期」再搵。")
            else:
                st.success(f"搵到 {len(filtered_pool)} 張")
        else:
            if pod_date is None:
                st.caption(f"共 {len(filtered_pool)} 張可上傳 POD 嘅單 (已濾走 Cancelled)。")
        if not filtered_pool.empty:
            filtered_pool = filtered_pool.sort_values(by="JobID", ascending=False)
            options = [format_job_option(r) for _, r in filtered_pool.iterrows()]
            jid_list = [str(r.get("JobID","")) for _, r in filtered_pool.iterrows()]
            default_idx = 0
            if qr_job and qr_job in jid_list:
                default_idx = jid_list.index(qr_job)
            sel_idx = st.selectbox("選擇要上傳 POD 嘅單", range(len(options)), format_func=lambda i: options[i], index=default_idx, key="v61_pod_select")
            sel_jid = jid_list[sel_idx]
            sel_row = filtered_pool[filtered_pool["JobID"].astype(str).str.strip() == sel_jid].iloc[0]
            with st.container(border=True):
                st.markdown(f"**{sel_jid}** | {sel_row.get('Client','')} | Status: {sel_row.get('Status','')} | Driver: {sel_row.get('Driver','')}")
                st.caption(f"{sel_row.get('From','')} -> {sel_row.get('To','')} | 📅 {sel_row.get('Date','')} {sel_row.get('DeliveryTime','')} | Internal: {sel_row.get('InternalNo','')}")
                st.write(f"📦 {str(sel_row.get('CargoDetail',''))[:300]}")
            pod_files = st.file_uploader("📸 上傳 POD 相 (可多張)", type=["jpg","png","jpeg"], accept_multiple_files=True, key="v61_pod_files")
            if pod_files:
                for pf in pod_files:
                    st.image(pf, caption=pf.name, use_container_width=True)
            if st.button(f"✅ 確認上傳 POD + 轉 Delivered ({sel_jid})", type="primary", key="v61_pod_confirm"):
                if not pod_files:
                    st.error("請先上傳最少 1 張 POD 相")
                else:
                    ok_count = 0
                    for pf in pod_files:
                        fb, b64 = compress_pod_for_sheet(pf)
                        if not b64:
                            st.error(f"{pf.name} 壓縮失敗，請影近啲再試")
                            continue
                        pod_id = f"POD-{now_hk().strftime('%m%d%H%M')}-{str(uuid.uuid4())[:4].upper()}"
                        ok1 = append_row_safe("PODs", [pod_id, sel_jid, pf.name, str(len(fb)), b64, operator, now_hk().strftime("%Y-%m-%d %H:%M:%S HKT"), now_hk().strftime("%Y-%m-%d %H:%M:%S HKT")])
                        if ok1:
                            ok_count += 1
                    if ok_count > 0:
                        set_job_delivered(sel_jid)
                        notify_delivered(sel_jid, operator, str(sel_row.get("Client","")), ok_count)
                        st.success(f"🎉 已上傳 {ok_count} 張 POD，{sel_jid} 已轉 Delivered，已通知 WhatsApp")
                        st.balloons()
                        st.cache_data.clear()
                        st.rerun()

if role == "driver":
    with tabs[1]:
        st.subheader("🚚 我的任務")
        my_active = get_my_active_jobs(df_jobs)
        my_hist = get_my_history_jobs(df_jobs)
        st.markdown(f"**進行中：{len(my_active)} 張**")
        if my_active.empty:
            st.info("暫無進行中任務")
        else:
            for _, r in my_active.sort_values(by="JobID", ascending=False).iterrows():
                with st.container(border=True):
                    st.markdown(f"**{r.get('JobID','')}** | {r.get('Client','')} | {r.get('Status','')}")
                    st.caption(f"{r.get('From','')} -> {r.get('To','')} | {r.get('Date','')} {r.get('DeliveryTime','')}")
                    if st.button("🖨️ 打印", key=f"v61_my_print_{r.get('JobID','')}_{_}"):
                        st.session_state[f"my_print_{r.get('JobID','')}"] = True
                    if st.session_state.get(f"my_print_{r.get('JobID','')}"):
                        st.components.v1.html(printable_order_html(r.to_dict()), height=750, scrolling=True)
        st.markdown(f"**已完成：{len(my_hist)} 張**")
        if not my_hist.empty:
            st.dataframe(my_hist[["JobID","Client","Date","Status","To"]].sort_values(by="JobID", ascending=False).head(50), use_container_width=True)
    with tabs[3]:
        st.subheader("💰 雜費")
        st.caption("上傳 POD 之後先好報雜費，唔係會對唔返單。")
        my_for_exp = get_my_jobs(df_jobs) if not df_jobs.empty else pd.DataFrame()
        if my_for_exp.empty:
            st.info("暫無單可以報雜費")
        else:
            exp_opts = [format_job_option(r) for _, r in my_for_exp.sort_values(by="JobID", ascending=False).iterrows()]
            exp_jids = [str(r.get("JobID","")) for _, r in my_for_exp.sort_values(by="JobID", ascending=False).iterrows()]
            exp_idx = st.selectbox("揀邊張單報雜費", range(len(exp_opts)), format_func=lambda i: exp_opts[i], key="v61_exp_driver_select")
            exp_jid = exp_jids[exp_idx]
            exp_row = my_for_exp[my_for_exp["JobID"].astype(str).str.strip() == exp_jid].iloc[0]
            with st.form("v61_exp_driver_form"):
                e_type = st.selectbox("費用類型", NEW_FEES, key="v61_exp_driver_type")
                e_amt = st.number_input("金額", min_value=0.0, step=1.0, key="v61_exp_driver_amt")
                e_remark = st.text_input("備註", key="v61_exp_driver_remark")
                if st.form_submit_button("✅ 儲存雜費 + 通知", type="primary"):
                    exp_id = f"EXP-{now_hk().strftime('%m%d%H%M')}-{str(uuid.uuid4())[:4].upper()}"
                    if append_row_safe("Expenses", [exp_id, str(today_hk()), exp_jid, operator, e_type, str(e_amt), e_remark, now_hk().strftime("%Y-%m-%d %H:%M:%S HKT")]):
                        notify_expense(exp_jid, operator, str(exp_row.get("Client","")), {e_type: e_amt}, e_amt)
                        st.success(f"已儲存 {e_type} ${e_amt:.0f}")
    with tabs[4]:
        st.subheader("📋 重複打印")
        if df_jobs.empty:
            st.info("無單")
        else:
            rp_search = st.text_input("🔍 搜尋要重印嘅單", key="v61_reprint_search")
            df_rp = df_jobs.copy()
            if rp_search.strip():
                s = rp_search.strip().lower()
                df_rp = df_rp[df_rp.apply(lambda r: s in str(r.get("JobID","")).lower() or s in str(r.get("Client","")).lower() or s in str(r.get("InternalNo","")).lower(), axis=1)]
            for _, r in df_rp.sort_values(by="JobID", ascending=False).head(50).iterrows():
                with st.container(border=True):
                    st.markdown(f"**{r.get('JobID','')}** | {r.get('Client','')} | {r.get('Date','')}")
                    if st.button("🖨️ 打印", key=f"v61_reprint_{r.get('JobID','')}_{_}"):
                        st.session_state[f"reprint_{r.get('JobID','')}"] = True
                    if st.session_state.get(f"reprint_{r.get('JobID','')}"):
                        st.components.v1.html(printable_order_html(r.to_dict()), height=750, scrolling=True)

if role in ["admin","op"]:
    with tabs[4]:
        st.subheader("💰 雜費")
        if df_jobs.empty:
            st.info("無單")
        else:
            exp_opts = [format_job_option(r) for _, r in df_jobs.sort_values(by="JobID", ascending=False).iterrows()]
            exp_jids = [str(r.get("JobID","")) for _, r in df_jobs.sort_values(by="JobID", ascending=False).iterrows()]
            exp_idx = st.selectbox("揀邊張單報雜費", range(len(exp_opts)), format_func=lambda i: exp_opts[i], key="v61_exp_admin_select")
            exp_jid = exp_jids[exp_idx]
            exp_row = df_jobs[df_jobs["JobID"].astype(str).str.strip() == exp_jid].iloc[0]
            st.caption(f"客戶：{exp_row.get('Client','')} | 司機：{exp_row.get('Driver','')}")
            with st.form("v61_exp_admin_form"):
                c1, c2 = st.columns(2)
                with c1:
                    e_driver = st.text_input("司機", value=str(exp_row.get("Driver","")), key="v61_exp_admin_driver")
                    e_type = st.selectbox("費用類型", NEW_FEES, key="v61_exp_admin_type")
                with c2:
                    e_amt = st.number_input("金額", min_value=0.0, step=1.0, key="v61_exp_admin_amt")
                    e_remark = st.text_input("備註", key="v61_exp_admin_remark")
                if st.form_submit_button("✅ 儲存雜費 + 通知", type="primary"):
                    exp_id = f"EXP-{now_hk().strftime('%m%d%H%M')}-{str(uuid.uuid4())[:4].upper()}"
                    if append_row_safe("Expenses", [exp_id, str(today_hk()), exp_jid, e_driver, e_type, str(e_amt), e_remark, now_hk().strftime("%Y-%m-%d %H:%M:%S HKT")]):
                        notify_expense(exp_jid, e_driver, str(exp_row.get("Client","")), {e_type: e_amt}, e_amt)
                        st.success(f"已儲存 {e_type} ${e_amt:.0f}")
            if not df_exp.empty:
                st.markdown("**最近雜費**")
                st.dataframe(df_exp.sort_values(by="ExpenseID", ascending=False).head(30), use_container_width=True)
    with tabs[5]:
        st.subheader("💵 每單費用")
        st.caption("按 Sync 會重新計晒每單嘅雜費總數。")
        if st.button("🔄 立即同步 OrderCosts", key="v61_costs_sync"):
            cnt = sync_order_costs_sheet()
            st.success(f"已同步 {cnt} 單")
        df_costs = load_df("OrderCosts")
        if df_costs.empty:
            st.info("暫無 OrderCosts，請撳上面同步")
        else:
            cost_search = st.text_input("🔍 搜尋 JobID / 客戶", key="v61_costs_search")
            df_c = df_costs.copy()
            if cost_search.strip():
                s = cost_search.strip().lower()
                df_c = df_c[df_c.apply(lambda r: s in str(r.get("JobID","")).lower() or s in str(r.get("Client","")).lower() or s in str(r.get("InternalNo","")).lower(), axis=1)]
            st.dataframe(df_c, use_container_width=True, height=500)
            if not df_c.empty:
                buf = io.BytesIO()
                with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                    df_c.to_excel(writer, index=False)
                st.download_button("📥 下載 OrderCosts Excel", data=buf.getvalue(), file_name=f"OrderCosts_{today_hk()}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with tabs[6]:
        st.subheader("📥 下載POD")
        if df_pods.empty:
            st.info("暫無 POD")
        else:
            dl_search = st.text_input("🔍 搜尋 JobID", placeholder="例如 JOB-1201-AB12", key="v61_dl_search")
            df_dl = df_pods.copy()
            if dl_search.strip():
                s = dl_search.strip().lower()
                df_dl = df_dl[df_dl["JobID"].astype(str).str.lower().str.contains(s)]
            st.caption(f"共 {len(df_dl)} 張 POD")
            st.dataframe(df_dl[["POD_ID","JobID","FileName","CreatedBy","CreatedAt_HKT"]].sort_values(by="CreatedAt_HKT", ascending=False).head(100), use_container_width=True)
            if not df_dl.empty:
                pod_opts = [f"{r.get('POD_ID','')} | {r.get('JobID','')} | {r.get('FileName','')}" for _, r in df_dl.sort_values(by="CreatedAt_HKT", ascending=False).head(100).iterrows()]
                pod_ids = [str(r.get("POD_ID","")) for _, r in df_dl.sort_values(by="CreatedAt_HKT", ascending=False).head(100).iterrows()]
                sel_p = st.selectbox("揀一張 POD 下載", range(len(pod_opts)), format_func=lambda i: pod_opts[i], key="v61_dl_select")
                sel_pod_id = pod_ids[sel_p]
                sel_pod_row = df_dl[df_dl["POD_ID"].astype(str).str.strip() == sel_pod_id].iloc[0]
                b64_str = str(sel_pod_row.get("Base64_Image",""))
                if b64_str:
                    try:
                        img_bytes = base64.b64decode(b64_str)
                        st.image(img_bytes, caption=f"{sel_pod_row.get('JobID','')} - {sel_pod_row.get('FileName','')}", use_container_width=True)
                        st.download_button("📥 下載呢張 POD", data=img_bytes, file_name=str(sel_pod_row.get("FileName","pod.jpg")), mime="image/jpeg", key="v61_dl_btn")
                    except Exception as e:
                        st.error(f"解碼失敗：{e}")
            if st.button("📦 下載全部 POD 做 ZIP (最多 100 張)", key="v61_dl_zip"):
                zbuf = io.BytesIO()
                with zipfile.ZipFile(zbuf, "w") as zf:
                    for _, r in df_dl.head(100).iterrows():
                        try:
                            b = base64.b64decode(str(r.get("Base64_Image","")))
                            zf.writestr(f"{r.get('JobID','')}_{r.get('FileName','pod.jpg')}", b)
                        except:
                            continue
                zbuf.seek(0)
                st.download_button("📥 撳呢度下載 ZIP", data=zbuf.getvalue(), file_name=f"PODs_{today_hk()}.zip", mime="application/zip", key="v61_dl_zip_btn")
