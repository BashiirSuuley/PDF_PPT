import subprocess, sys

# Force install at runtime — fixes Streamlit Cloud module errors
subprocess.run([sys.executable, "-m", "pip", "install", "--quiet",
                "anthropic==0.25.0", "httpx==0.27.0"], check=True)

import anthropic
import streamlit as st
import json
import base64
import os
import re

st.set_page_config(
    page_title="PDF → PowerPoint · AI Converter",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=DM+Sans:wght@300;400;500&display=swap');
html,body,[class*=css]{font-family:'DM Sans',sans-serif;background:#0f0f0f !important;color:#e8e0d8 !important;}
.stApp{background:#0f0f0f !important;}
section[data-testid=stSidebar]{background:#0a0a0a !important;border-right:1px solid #222;}
section[data-testid=stSidebar] *{color:#aaa !important;}
.hero{background:linear-gradient(135deg,#1a1a2e 0%,#16213e 50%,#0f3460 100%);
  border-radius:16px;padding:2.5rem 2rem;margin-bottom:1.5rem;text-align:center;border:1px solid #1e3a5f;}
.hero h1{font-family:'Syne',sans-serif;font-size:2.4rem;font-weight:800;color:#fff;margin:0 0 .5rem;}
.hero p{font-size:1rem;color:#7ab3d4;margin:0;}
.step-card{background:#161616;border:1px solid #222;border-radius:12px;padding:1.2rem 1.4rem;margin-bottom:.8rem;}
.progress-bar{background:#1a1a1a;border-radius:8px;height:6px;overflow:hidden;margin:.5rem 0;}
.progress-fill{height:100%;border-radius:8px;background:linear-gradient(90deg,#1e90ff,#00c896);transition:width .4s ease;}
.slide-preview{background:#1a1a2e;border:1px solid #1e3a5f;border-radius:8px;padding:.8rem;margin-bottom:.5rem;}
.slide-num{font-size:.7rem;font-weight:700;color:#1e90ff;text-transform:uppercase;letter-spacing:.1em;margin-bottom:.3rem;}
.slide-title-prev{font-size:.95rem;font-weight:600;color:#fff;margin-bottom:.3rem;}
.slide-bullets{color:#7ab3d4;font-size:.78rem;line-height:1.6;}
.success-box{background:#0a1e0a;border:1px solid #1a4a1a;border-radius:12px;padding:1.5rem;text-align:center;}
.success-title{font-family:'Syne',sans-serif;font-size:1.4rem;font-weight:700;color:#00c896;}
.success-sub{font-size:.85rem;color:#7ab3d4;margin-top:.3rem;}
#MainMenu,footer,header{visibility:hidden;}
</style>
""", unsafe_allow_html=True)

THEMES = {
    "Midnight Executive": {"bg":"1E2761","accent":"4A90D9","text":"FFFFFF","sub":"CADCFC","dark":True},
    "Ocean Depth":        {"bg":"065A82","accent":"21B0FF","text":"FFFFFF","sub":"A8D8F0","dark":True},
    "Forest Pro":         {"bg":"1B4332","accent":"52B788","text":"FFFFFF","sub":"B7E4C7","dark":True},
    "Cherry Bold":        {"bg":"990011","accent":"FF6B6B","text":"FFFFFF","sub":"FFD6D6","dark":True},
    "Charcoal Clean":     {"bg":"2D2D2D","accent":"00D4FF","text":"FFFFFF","sub":"B0B0B0","dark":True},
    "Clean White":        {"bg":"FFFFFF","accent":"2563EB","text":"1E1E1E","sub":"6B7280","dark":False},
    "Warm Ivory":         {"bg":"FAFAF5","accent":"B85042","text":"1E1E1E","sub":"6B6B6B","dark":False},
    "Teal Professional":  {"bg":"028090","accent":"02C39A","text":"FFFFFF","sub":"A8E6DF","dark":True},
}

st.markdown("""
<div class="hero">
  <h1>📄 → 📊 PDF to PowerPoint</h1>
  <p>Upload any PDF · AI extracts real content · Generates a beautiful professional presentation</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 🔑 Anthropic API Key")
    api_key = st.text_input("", type="password", placeholder="sk-ant-...", label_visibility="collapsed")
    st.caption("Get free at [console.anthropic.com](https://console.anthropic.com)")
    st.markdown("---")
    st.markdown("### 🎨 Theme")
    selected_theme = st.selectbox("", list(THEMES.keys()), label_visibility="collapsed")
    st.markdown("---")
    st.markdown("### ⚙️ Settings")
    num_slides      = st.slider("Number of slides", 6, 20, 10)
    pres_style      = st.selectbox("Style", ["Executive Summary","Detailed Report","Academic / Research","Business Pitch","Training / Workshop"])
    custom_focus    = st.text_input("Focus topic (optional)", placeholder="e.g. financials, key findings...")
    incl_charts     = st.checkbox("Auto-detect data for charts", value=True)
    incl_summary    = st.checkbox("Executive summary slide",     value=True)
    incl_conclusion = st.checkbox("Conclusion / next steps",     value=True)

col1, col2 = st.columns([1.2, 1])
with col1:
    st.markdown("### 📤 Upload PDF")
    uploaded = st.file_uploader("", type=["pdf"], label_visibility="collapsed")
    if uploaded:
        st.markdown(f"""
        <div class="step-card">
          <div style="font-size:1.4rem;color:#00c896">✓</div>
          <div style="font-weight:600;color:#fff">{uploaded.name}</div>
          <div style="font-size:.82rem;color:#666">{len(uploaded.getvalue())//1024} KB · Ready</div>
        </div>""", unsafe_allow_html=True)

with col2:
    st.markdown("### 📊 Slide preview")
    preview_box = st.empty()
    preview_box.markdown("""
    <div style="background:#161616;border:1px dashed #333;border-radius:12px;
                padding:3rem 2rem;text-align:center;color:#444;font-size:.9rem">
        <div style="font-size:3rem;margin-bottom:.8rem">📊</div>
        Upload a PDF and click Generate
    </div>""", unsafe_allow_html=True)

st.markdown("---")
_, btn_col, _ = st.columns([1,2,1])
with btn_col:
    generate = st.button("✨  Generate PowerPoint", use_container_width=True, type="primary")

if generate:
    if not api_key:
        st.error("Please enter your Anthropic API key in the sidebar.")
        st.stop()
    if not uploaded:
        st.error("Please upload a PDF file.")
        st.stop()

    theme     = THEMES[selected_theme]
    status_el = st.empty()
    prog_el   = st.empty()

    def show_progress(msg, pct):
        status_el.markdown(f'<div style="text-align:center;font-size:.9rem;color:#7ab3d4;margin:.5rem 0">{msg}</div>', unsafe_allow_html=True)
        prog_el.markdown(f'<div class="progress-bar"><div class="progress-fill" style="width:{pct}%"></div></div>', unsafe_allow_html=True)

    try:
        show_progress("📖 Reading PDF…", 10)
        pdf_b64 = base64.standard_b64encode(uploaded.getvalue()).decode()
        client  = anthropic.Anthropic(api_key=api_key)

        show_progress("🧠 AI analysing document…", 28)

        prompt = f"""You are an expert presentation designer.
Analyse this PDF thoroughly. Extract ALL real content — facts, numbers, quotes, statistics.
Create a structured JSON plan for a {num_slides}-slide {pres_style} presentation.

Rules:
- Use ONLY facts found in the PDF. Never invent content.
- Each slide must be content-rich with specific data from the document.
{"- Slide 1 must be an executive summary." if incl_summary else ""}
{"- Final slide must be conclusion/next steps." if incl_conclusion else ""}
{"- Identify any numerical data for charts." if incl_charts else ""}
{"- Focus especially on: " + custom_focus if custom_focus else ""}

Return ONLY valid JSON (no markdown fences):
{{
  "title": "...",
  "subtitle": "...",
  "author": "...",
  "slides": [
    {{"slide_num":1,"type":"title","title":"...","subtitle":"...","body":"..."}},
    {{"slide_num":2,"type":"bullets","title":"...","bullets":["Real point 1","Point 2","Point 3","Point 4","Point 5"]}},
    {{"slide_num":3,"type":"two_col","title":"...","left_title":"...","left_points":["...","...","..."],"right_title":"...","right_points":["...","...","..."]}},
    {{"slide_num":4,"type":"chart","title":"...","chart_type":"bar","chart_labels":["A","B","C"],"chart_values":[100,200,150],"chart_title":"...","body":"..."}},
    {{"slide_num":5,"type":"stat_callout","title":"...","stats":[{{"value":"87%","label":"..."}},{{"value":"$2M","label":"..."}},{{"value":"3x","label":"..."}}],"body":"..."}},
    {{"slide_num":6,"type":"conclusion","title":"...","bullets":["Takeaway 1","Takeaway 2","Next step 1","Next step 2"]}}
  ]
}}
Use all these types across {num_slides} slides. Mix types — no two consecutive slides same type."""

        resp = client.messages.create(
            model="claude-opus-4-5",
            max_tokens=4096,
            messages=[{
                "role": "user",
                "content": [
                    {"type":"document","source":{"type":"base64","media_type":"application/pdf","data":pdf_b64}},
                    {"type":"text","text":prompt}
                ]
            }]
        )

        raw  = resp.content[0].text.strip()
        raw  = re.sub(r"^```(?:json)?","",raw).strip()
        raw  = re.sub(r"```$","",raw).strip()
        plan = json.loads(raw)

        show_progress("✅ Content extracted — building slides…", 52)

        # preview
        prev = ""
        for s in plan.get("slides",[])[:6]:
            bl = ""
            if s.get("bullets"):  bl = "".join(f"· {b}<br>" for b in s["bullets"][:3])
            elif s.get("stats"):  bl = " | ".join(f"<b>{x['value']}</b> {x['label']}" for x in s["stats"][:3])
            elif s.get("left_points"): bl = "".join(f"· {b}<br>" for b in s["left_points"][:2])
            prev += f'<div class="slide-preview"><div class="slide-num">Slide {s.get("slide_num","")} · {s.get("type","").upper()}</div><div class="slide-title-prev">{s.get("title","")}</div><div class="slide-bullets">{bl}</div></div>'
        preview_box.markdown(prev, unsafe_allow_html=True)

        show_progress("🎨 Designing slides…", 68)
        subprocess.run(["npm","install","-g","pptxgenjs"], capture_output=True, check=False)

        bg   = theme["bg"];  acc = theme["accent"]
        txt  = theme["text"]; sub = theme["sub"]
        card = "1E2A3A" if theme["dark"] else "F0F4F8"

        def esc(v):
            return str(v).replace("\\","\\\\").replace('"','\\"').replace("\n"," ").replace("\r","")

        def bullet_arr(items, sz=15):
            parts = []
            for i,b in enumerate(items):
                bl = esc(b)
                br = "true" if i < len(items)-1 else "false"
                parts.append(f'{{text:"{bl}",options:{{bullet:true,breakLine:{br},fontSize:{sz},color:"{sub}",paraSpaceAfter:6}}}}')
            return "[" + ",".join(parts) + "]"

        def hdr(stitle):
            return (
                f'sl.addShape(pres.shapes.RECTANGLE,{{x:0,y:0,w:10,h:0.12,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                f'sl.addShape(pres.shapes.RECTANGLE,{{x:0.4,y:0.22,w:9.2,h:0.88,fill:{{color:"{card}"}},line:{{color:"{acc}",pt:0}}}});'
                f'sl.addText("{stitle}",{{x:0.6,y:0.24,w:8.8,h:0.84,fontSize:24,bold:true,color:"{txt}",fontFace:"Georgia",valign:"middle",margin:0}});'
            )

        slides_js = []
        for s in plan.get("slides",[]):
            stype  = s.get("type","bullets")
            stitle = esc(s.get("title",""))
            snum   = s.get("slide_num","")
            ftr    = f'sl.addText("{snum}",{{x:9.2,y:5.25,w:0.5,h:0.25,fontSize:9,color:"{sub}",align:"right"}});'

            if stype == "title":
                st2 = esc(s.get("subtitle",""));  auth = esc(plan.get("author",""))
                js = f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};sl.addShape(pres.shapes.RECTANGLE,{{x:0,y:0,w:0.18,h:5.625,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});sl.addText("{stitle}",{{x:0.5,y:1.3,w:9,h:1.9,fontSize:40,bold:true,color:"{txt}",fontFace:"Georgia",valign:"middle"}});sl.addText("{st2}",{{x:0.5,y:3.3,w:9,h:0.8,fontSize:18,color:"{sub}",fontFace:"Calibri"}});sl.addText("{auth}",{{x:0.5,y:4.8,w:9,h:0.5,fontSize:12,color:"{sub}",fontFace:"Calibri",italic:true}});sl.addShape(pres.shapes.RECTANGLE,{{x:0.5,y:5.2,w:2,h:0.05,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}}); }}'

            elif stype == "bullets":
                ba = bullet_arr(s.get("bullets",[]))
                js = f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};{hdr(stitle)}sl.addText({ba},{{x:0.6,y:1.28,w:8.8,h:4.1,fontFace:"Calibri",valign:"top"}});{ftr}}}'

            elif stype == "two_col":
                lt=esc(s.get("left_title","Left")); rt=esc(s.get("right_title","Right"))
                lba=bullet_arr(s.get("left_points",[]),14); rba=bullet_arr(s.get("right_points",[]),14)
                js = (f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0,y:0,w:10,h:0.12,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                      f'sl.addText("{stitle}",{{x:0.4,y:0.18,w:9.2,h:0.75,fontSize:26,bold:true,color:"{txt}",fontFace:"Georgia",valign:"middle"}});'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0.3,y:1.05,w:4.5,h:4.2,fill:{{color:"{card}"}},line:{{color:"{acc}",pt:1}}}});'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0.3,y:1.05,w:4.5,h:0.48,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                      f'sl.addText("{lt}",{{x:0.4,y:1.06,w:4.3,h:0.46,fontSize:13,bold:true,color:"FFFFFF",fontFace:"Calibri",valign:"middle",margin:0}});'
                      f'sl.addText({lba},{{x:0.4,y:1.62,w:4.3,h:3.5,fontFace:"Calibri",valign:"top"}});'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:5.2,y:1.05,w:4.5,h:4.2,fill:{{color:"{card}"}},line:{{color:"{acc}",pt:1}}}});'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:5.2,y:1.05,w:4.5,h:0.48,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                      f'sl.addText("{rt}",{{x:5.3,y:1.06,w:4.3,h:0.46,fontSize:13,bold:true,color:"FFFFFF",fontFace:"Calibri",valign:"middle",margin:0}});'
                      f'sl.addText({rba},{{x:5.3,y:1.62,w:4.3,h:3.5,fontFace:"Calibri",valign:"top"}});'
                      f'{ftr}}}')

            elif stype == "chart":
                labels=json.dumps(s.get("chart_labels",["A","B","C"]))
                values=json.dumps(s.get("chart_values",[1,2,3]))
                ctitle=esc(s.get("chart_title",stitle)); body=esc(s.get("body",""))
                cmap={"bar":"pres.charts.BAR","line":"pres.charts.LINE","pie":"pres.charts.PIE","column":"pres.charts.BAR"}
                ct=cmap.get(s.get("chart_type","bar").lower(),"pres.charts.BAR")
                js = (f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};{hdr(stitle)}'
                      f'sl.addChart({ct},[{{name:"{ctitle}",labels:{labels},values:{values}}}],'
                      f'{{x:0.4,y:1.22,w:9.2,h:3.85,barDir:"col",'
                      f'chartColors:["{acc}","3498DB","2ECC71","E74C3C","9B59B6"],'
                      f'chartArea:{{fill:{{color:"{card}"}}}},'
                      f'catAxisLabelColor:"{sub}",valAxisLabelColor:"{sub}",'
                      f'valGridLine:{{color:"333333",size:0.5}},catGridLine:{{style:"none"}},'
                      f'showValue:true,dataLabelColor:"{txt}",showLegend:false}});'
                      f'sl.addText("{body}",{{x:0.4,y:5.15,w:9.2,h:0.35,fontSize:10,color:"{sub}",fontFace:"Calibri",italic:true}});'
                      f'{ftr}}}')

            elif stype == "stat_callout":
                stats=s.get("stats",[]); body=esc(s.get("body",""))
                xpos=[0.3,3.5,6.7]; stat_s=""
                for i,st_item in enumerate(stats[:3]):
                    xp=xpos[i]; val=esc(st_item.get("value","")); lbl=esc(st_item.get("label",""))
                    stat_s += (f'sl.addShape(pres.shapes.RECTANGLE,{{x:{xp},y:1.2,w:3.0,h:2.8,fill:{{color:"{card}"}},line:{{color:"{acc}",pt:1}}}});'
                               f'sl.addShape(pres.shapes.RECTANGLE,{{x:{xp},y:1.2,w:3.0,h:0.12,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                               f'sl.addText("{val}",{{x:{xp+0.1},y:1.55,w:2.8,h:1.3,fontSize:44,bold:true,color:"{acc}",fontFace:"Georgia",align:"center",valign:"middle"}});'
                               f'sl.addText("{lbl}",{{x:{xp+0.1},y:2.85,w:2.8,h:0.7,fontSize:13,color:"{sub}",fontFace:"Calibri",align:"center",valign:"middle"}});')
                js = f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};{hdr(stitle)}{stat_s}sl.addText("{body}",{{x:0.4,y:4.2,w:9.2,h:0.9,fontSize:13,color:"{sub}",fontFace:"Calibri",valign:"top"}});{ftr}}}'

            elif stype == "quote":
                quote=esc(s.get("body",s.get("quote",""))); auth=esc(s.get("author",""))
                js = (f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0,y:0,w:0.18,h:5.625,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                      f'sl.addText("\\u201C",{{x:0.5,y:0.3,w:2,h:1.5,fontSize:96,color:"{acc}",fontFace:"Georgia",bold:true}});'
                      f'sl.addText("{quote}",{{x:0.8,y:1.1,w:8.5,h:3.0,fontSize:22,color:"{txt}",fontFace:"Georgia",italic:true,valign:"middle"}});'
                      f'sl.addText("\\u2014 {auth}",{{x:0.8,y:4.3,w:8.5,h:0.6,fontSize:15,color:"{sub}",fontFace:"Calibri"}});}}'  )

            elif stype == "conclusion":
                ba = bullet_arr(s.get("bullets",[]))
                js = (f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0,y:0,w:10,h:0.12,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0,y:5.5,w:10,h:0.125,fill:{{color:"{acc}"}},line:{{color:"{acc}"}}}});'
                      f'sl.addText("{stitle}",{{x:0.4,y:0.18,w:9.2,h:0.85,fontSize:28,bold:true,color:"{txt}",fontFace:"Georgia",valign:"middle"}});'
                      f'sl.addShape(pres.shapes.RECTANGLE,{{x:0.4,y:1.1,w:9.2,h:3.9,fill:{{color:"{card}"}},line:{{color:"{acc}",pt:1}}}});'
                      f'sl.addText({ba},{{x:0.6,y:1.2,w:8.8,h:3.7,fontFace:"Calibri",valign:"top"}});'
                      f'{ftr}}}')
            else:
                items=s.get("bullets",[s.get("body","")]); ba=bullet_arr([x for x in items if x])
                js = f'{{let sl=pres.addSlide();sl.background={{color:"{bg}"}};{hdr(stitle)}sl.addText({ba},{{x:0.6,y:1.28,w:8.8,h:4.1,fontFace:"Calibri",valign:"top"}});{ftr}}}'

            slides_js.append(js)

        pptx_path = "/tmp/output_pres.pptx"
        js_path   = "/tmp/make_pres.js"
        pptx_title = esc(plan.get("title","Presentation"))

        with open(js_path,"w") as f:
            f.write(f'const pptxgen=require("pptxgenjs");let pres=new pptxgen();pres.layout="LAYOUT_16x9";pres.title="{pptx_title}";{"".join(slides_js)}pres.writeFile({{fileName:"{pptx_path}"}}).then(()=>console.log("OK")).catch(e=>{{console.error(e);process.exit(1);}});')

        show_progress("⚙️ Generating PPTX…", 84)
        result = subprocess.run(["node", js_path], capture_output=True, text=True, timeout=90)

        if result.returncode != 0:
            st.error("PPTX generation failed.")
            st.code(result.stderr[:1000])
            st.stop()

        show_progress("✅ Done!", 100)
        with open(pptx_path,"rb") as f:
            pptx_bytes = f.read()

        status_el.empty(); prog_el.empty()

        n = len(plan.get("slides",[]))
        st.markdown(f'<div class="success-box"><div style="font-size:3rem">🎉</div><div class="success-title">Presentation Ready!</div><div class="success-sub">{n} slides · {selected_theme} · {len(pptx_bytes)//1024} KB</div></div>', unsafe_allow_html=True)

        safe = re.sub(r"[^a-zA-Z0-9_\- ]","",plan.get("title","presentation"))[:40].strip().replace(" ","_")
        st.download_button("⬇️  Download PowerPoint (.pptx)", data=pptx_bytes,
            file_name=f"{safe}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True)

        with st.expander("📋 View all slide content"):
            for s in plan.get("slides",[]):
                st.markdown(f"**Slide {s.get('slide_num')} — {s.get('title')}** `{s.get('type')}`")
                for b in s.get("bullets",[]): st.markdown(f"  - {b}")
                for x in s.get("stats",[]): st.markdown(f"  - **{x['value']}** — {x['label']}")
                if s.get("body"): st.markdown(f"  *{s['body']}*")
                st.markdown("---")

    except json.JSONDecodeError as e:
        st.error(f"Could not parse AI response: {e}")
        with st.expander("Raw response"): st.code(raw[:3000])
    except anthropic.AuthenticationError:
        st.error("Invalid API key.")
    except anthropic.RateLimitError:
        st.error("Rate limit. Please wait and try again.")
    except subprocess.TimeoutExpired:
        st.error("Timed out. Try with fewer slides.")
    except Exception as e:
        st.error(f"Error: {e}")
        import traceback; st.code(traceback.format_exc())
