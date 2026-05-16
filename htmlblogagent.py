import streamlit as st
import ftplib
import re
import json
import mammoth
from io import BytesIO
from datetime import datetime
import os

st.set_page_config(page_title="BPA Blog Agent", page_icon="✍️", layout="wide")

st.markdown("""
<style>
    .main .block-container { max-width: 960px; padding-top: 2rem; }
    #MainMenu, footer, header { visibility: hidden; }
    .blog-preview {
        font-family: Arial, sans-serif;
        max-width: 780px;
        margin: 0 auto;
        padding: 2rem;
        background: white;
        border-radius: 12px;
        border: 1px solid #e0e0e0;
        color: #1a1a1a;
    }
    .blog-preview h1 { font-size: 2rem; font-weight: 700; text-align: center; margin-bottom: 1.5rem; }
    .blog-preview h2 { font-size: 1.4rem; font-weight: 700; margin-top: 2rem; }
    .blog-preview h3 { font-size: 1.2rem; font-weight: 700; margin-top: 1.5rem; }
    .blog-preview p  { font-size: 1rem; line-height: 1.8; margin-bottom: 1rem; }
    .blog-preview ul, .blog-preview ol { margin-left: 1.5rem; margin-bottom: 1rem; }
    .blog-preview .faq-section { margin-top: 2rem; padding-top: 1rem; border-top: 1px solid #eee; }
    .blog-preview .faq-q { font-weight: 700; margin-bottom: 0.3rem; }
    .blog-preview .faq-a { margin-bottom: 1rem; }
    .blog-preview .meta-box {
        background: #f0f4ff;
        border-radius: 8px;
        padding: 1rem 1.5rem;
        margin-top: 2rem;
        font-size: 0.85rem;
        color: #555;
    }
    .blog-preview .meta-box strong { color: #333; }
    .guideline-box {
        background: #f9fafb;
        border: 1px solid #e5e7eb;
        border-radius: 10px;
        padding: 1.5rem 2rem;
        font-size: 0.95rem;
        line-height: 1.8;
    }
    .guideline-box h4 { color: #1d4ed8; margin-top: 1.2rem; }
    .guideline-box code {
        background: #e5e7eb;
        border-radius: 4px;
        padding: 1px 6px;
        font-size: 0.88rem;
    }
    .guideline-box table { width: 100%; border-collapse: collapse; margin-top: 0.5rem; }
    .guideline-box th { background: #e5e7eb; padding: 6px 10px; text-align: left; font-size: 0.85rem; }
    .guideline-box td { padding: 6px 10px; border-bottom: 1px solid #e5e7eb; font-size: 0.85rem; }
</style>
""", unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ✍️ BPA Blog Agent")
    st.caption("Upload Word file → preview → publish via FTP.")
    st.divider()

    st.markdown("#### 🔑 FTP Credentials")
    ftp_host     = st.text_input("FTP Host",          placeholder="ftp.bpadigitalmarket.com")
    ftp_user     = st.text_input("FTP Username",      placeholder="blogagent@bpadigitalmarket.com")
    ftp_password = st.text_input("FTP Password",      type="password")
    ftp_path     = st.text_input("Blog folder path",  value="blog",
                                 help="Path where blog HTML files go (relative to FTP root)")
    blog_index   = st.text_input("Blog listing page", value="blog.html",
                                 help="Path to your main blog listing page")
    site_url     = st.text_input("Site URL",          value="https://www.bpadigitalmarket.com")

    if ftp_host and ftp_user and ftp_password:
        st.success("✅ FTP ready")
    else:
        st.warning("Add FTP credentials to publish")

    st.divider()
    st.markdown("#### 📄 Upload Blog File")
    uploaded_file = st.file_uploader("Upload Word file (.docx)", type=["docx"])
    if uploaded_file:
        st.success(f"✅ {uploaded_file.name}")

    st.divider()
    if st.button("🗑️ Clear all", use_container_width=True):
        st.session_state.parsed_doc       = None
        st.session_state.show_guidelines  = False
        st.session_state.previewing_draft = None
        st.rerun()

# ── Helpers ───────────────────────────────────────────────────────────────────
def slug_from_title(title):
    return re.sub(r"[^a-z0-9]+", "-", title.lower()).strip("-")

def clean_slug(slug):
    slug = slug.strip().lower()
    slug = re.sub(r"[^a-z0-9\-]+", "-", slug)
    slug = re.sub(r"-+", "-", slug)
    return slug.strip("-")

# ── FAQ parsers ───────────────────────────────────────────────────────────────
def parse_faq_qa_format(faq_html):
    plain = re.sub('<[^>]+>', '\n', faq_html)
    plain = re.sub(r'\n+', '\n', plain).strip()
    pairs = re.findall(r'Q[:\.]?\s*(.+?)\s*A[:\.]?\s*(.+?)(?=Q[:\.]|$)', plain, re.DOTALL)
    result = []
    for q, a in pairs:
        q = q.strip().rstrip("?") + "?"
        a = a.strip()
        if q and a:
            result.append((q, a))
    return result

def parse_faq_numbered_format(faq_html):
    plain = re.sub('<[^>]+>', '\n', faq_html)
    plain = re.sub(r'\n+', '\n', plain).strip()
    lines = [l.strip() for l in plain.split('\n') if l.strip()]
    lines = [l for l in lines if not re.match(r'(?i)^(frequently\s*asked|faq)', l)]
    pairs = []
    i = 0
    while i < len(lines):
        q_match = re.match(r'^\d+[\.\)]\s*(.+)', lines[i])
        if q_match:
            question     = q_match.group(1).strip()
            answer_lines = []
            i += 1
            while i < len(lines) and not re.match(r'^\d+[\.\)]\s*', lines[i]):
                answer_lines.append(lines[i])
                i += 1
            answer = " ".join(answer_lines).strip()
            if question and answer:
                if not question.endswith("?"):
                    question += "?"
                pairs.append((question, answer))
        else:
            i += 1
    return pairs

def parse_faq_pairs(faq_html, fmt="Auto detect"):
    if fmt == "Q: / A: format":
        return parse_faq_qa_format(faq_html)
    elif fmt == "Numbered list (1. 2. 3.)":
        return parse_faq_numbered_format(faq_html)
    else:
        plain = re.sub('<[^>]+>', '', faq_html)
        if re.search(r'Q[:\.]', plain):
            return parse_faq_qa_format(faq_html)
        elif re.search(r'^\d+[\.\)]', plain, re.MULTILINE):
            return parse_faq_numbered_format(faq_html)
        return []

def faq_to_schema(faq_html, fmt="Auto detect"):
    pairs = parse_faq_pairs(faq_html, fmt)
    if not pairs:
        return ""
    entities = []
    for question, answer in pairs:
        entities.append({
            "@type": "Question",
            "name":  question,
            "acceptedAnswer": {"@type": "Answer", "text": answer}
        })
    return json.dumps({
        "@context":   "https://schema.org",
        "@type":      "FAQPage",
        "mainEntity": entities
    }, indent=2)

def faq_to_html(faq_html, fmt="Auto detect"):
    pairs = parse_faq_pairs(faq_html, fmt)
    if not pairs:
        return ""
    items = ""
    for q, a in pairs:
        items += f"""
        <div class="faq-item">
            <p class="faq-q"><strong>Q: {q}</strong></p>
            <p class="faq-a">A: {a}</p>
        </div>"""
    return f'<div class="faq-section"><h2>Frequently Asked Questions</h2>{items}</div>'

# ── HTML generator ────────────────────────────────────────────────────────────
def generate_blog_html(title, body_html, faq_html, meta_title,
                       meta_desc, schema_json, permalink, site_url, faq_fmt):
    faq_section  = faq_to_html(faq_html, faq_fmt) if faq_html else ""
    schema_block = f'<script type="application/ld+json">\n{schema_json}\n</script>' if schema_json else ""
    pub_date     = datetime.now().strftime("%B %d, %Y")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8"/>
    <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
    <title>{meta_title}</title>
    <meta name="description" content="{meta_desc}"/>
    <meta property="og:title" content="{meta_title}"/>
    <meta property="og:description" content="{meta_desc}"/>
    <meta property="og:url" content="{site_url}/blog/{permalink}"/>
    <meta property="og:type" content="article"/>
    <link rel="canonical" href="{site_url}/blog/{permalink}"/>
    {schema_block}
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: Arial, sans-serif; background: #fff; color: #111; }}
        header {{ background: #000; padding: 1rem 2rem; }}
        header nav ul {{ list-style: none; display: flex; justify-content: center; gap: 2rem; }}
        header nav ul li a {{ color: #fff; text-decoration: none; font-size: 1rem; }}
        header nav ul li a:hover {{ text-decoration: underline; }}
        .container {{
            max-width: 860px;
            margin: 2rem auto;
            padding: 2rem;
            border: 1px solid #ddd;
            border-radius: 10px;
        }}
        h1 {{ font-size: 2rem; font-weight: 700; text-align: center; margin-bottom: 0.5rem; }}
        .post-date {{ text-align: center; font-size: 0.85rem; color: #888; margin-bottom: 1.5rem; }}
        h2 {{ font-size: 1.4rem; font-weight: 700; margin: 2rem 0 0.5rem; }}
        h3 {{ font-size: 1.2rem; font-weight: 700; margin: 1.5rem 0 0.5rem; }}
        p  {{ font-size: 1rem; line-height: 1.8; margin-bottom: 1rem; }}
        ul, ol {{ margin-left: 1.5rem; margin-bottom: 1rem; line-height: 1.8; }}
        a  {{ color: #1a0dab; }}
        .faq-section {{ margin-top: 2rem; padding-top: 1rem; border-top: 1px solid #eee; }}
        .faq-item {{ margin-bottom: 1.2rem; }}
        .faq-q {{ font-weight: 700; margin-bottom: 0.3rem; }}
        .faq-a {{ color: #333; }}
        footer {{
            text-align: center;
            padding: 2rem;
            font-size: 0.85rem;
            color: #888;
            border-top: 1px solid #eee;
            margin-top: 3rem;
        }}
        @media (max-width: 600px) {{
            .container {{ padding: 1rem; margin: 1rem; }}
            h1 {{ font-size: 1.5rem; }}
            header nav ul {{ gap: 1rem; }}
        }}
    </style>
</head>
<body>
    <header>
        <div class="container" style="border:none;margin:0;padding:0.5rem 2rem;max-width:100%;">
            <nav>
                <ul>
                    <li><a href="{site_url}/index.html">Home</a></li>
                    <li><a href="{site_url}/blog.html">Blog</a></li>
                    <li><a href="{site_url}/about.html">About</a></li>
                    <li><a href="{site_url}/contact-us.html">Contact</a></li>
                </ul>
            </nav>
        </div>
    </header>
    <div class="container">
        <h1>{title}</h1>
        <p class="post-date">{pub_date}</p>
        {body_html}
        {faq_section}
    </div>
    <footer>&copy; {datetime.now().year} BPA Digital Market. All rights reserved.</footer>
</body>
</html>"""

# ── Blog listing card matching exact BPA style ────────────────────────────────
def generate_blog_card(title, excerpt, permalink):
    return f"""
        <div class="blog-post">
            <h3>{title}</h3>
            <p>{excerpt}</p>
            <p><a href="/blog/{permalink}">{permalink}.html</a></p>
        </div>"""

# ── FTP functions ─────────────────────────────────────────────────────────────
def ftp_connect():
    ftp = ftplib.FTP()
    ftp.connect(ftp_host, 21, timeout=30)
    ftp.login(ftp_user, ftp_password)
    return ftp

def ftp_navigate_from_root(ftp, path):
    ftp.cwd("/")
    for part in path.strip("/").split("/"):
        if part:
            try:
                ftp.cwd(part)
            except:
                ftp.mkd(part)
                ftp.cwd(part)

def ftp_upload_file(content, remote_path, filename):
    try:
        ftp = ftp_connect()
        if remote_path:
            ftp_navigate_from_root(ftp, remote_path)
        ftp.storbinary(f"STOR {filename}", BytesIO(content.encode("utf-8")))
        ftp.quit()
        return True, "success"
    except Exception as e:
        return False, str(e)

def ftp_upload_htaccess():
    htaccess = """Options -Indexes
RewriteEngine On
RewriteCond %{REQUEST_FILENAME} !-f
RewriteCond %{REQUEST_FILENAME} !-d
RewriteRule ^([^\\.]+)$ $1.html [NC,L]"""
    try:
        ftp = ftp_connect()
        if ftp_path:
            ftp_navigate_from_root(ftp, ftp_path)
        existing = ftp.nlst()
        if ".htaccess" not in existing:
            ftp.storbinary("STOR .htaccess", BytesIO(htaccess.encode("utf-8")))
        ftp.quit()
        return True
    except:
        return False

def test_ftp_connection():
    try:
        ftp = ftp_connect()
        ftp.quit()
        return True, "success"
    except Exception as e:
        return False, str(e)

def update_blog_listing(title, excerpt, permalink):
    try:
        ftp   = ftp_connect()
        parts = blog_index.strip("/").split("/")
        fname = parts[-1]
        folder = "/".join(parts[:-1]) if len(parts) > 1 else ""

        # Navigate from root
        if folder:
            ftp_navigate_from_root(ftp, folder)
        else:
            ftp.cwd("/")

        # Download existing blog listing
        buffer = BytesIO()
        try:
            ftp.retrbinary(f"RETR {fname}", buffer.write)
            html_content = buffer.getvalue().decode("utf-8")
        except:
            st.warning("Could not download blog.html — listing not updated.")
            ftp.quit()
            return False, "Could not download blog listing page"

        # Generate new card matching BPA exact style
        new_card = generate_blog_card(title, excerpt, permalink)

        # Inject AFTER <div class="container main"> — exact match to BPA structure
        marker = '<div class="container main">'
        if marker in html_content:
            idx          = html_content.index(marker) + len(marker)
            html_content = html_content[:idx] + "\n" + new_card + html_content[idx:]
            inserted     = True
        else:
            # Fallback markers
            fallback_markers = [
                '<div class="blog-post">',
                '<div class="blog-list">',
                '<main>',
            ]
            inserted = False
            for m in fallback_markers:
                if m in html_content:
                    idx          = html_content.index(m)
                    html_content = html_content[:idx] + new_card + "\n" + html_content[idx:]
                    inserted     = True
                    break
            if not inserted:
                html_content = html_content.replace("</body>", new_card + "\n</body>")

        # Re-upload
        ftp.storbinary(f"STOR {fname}", BytesIO(html_content.encode("utf-8")))
        ftp.quit()
        return True, "success"
    except Exception as e:
        return False, str(e)

# ── Draft storage ─────────────────────────────────────────────────────────────
DRAFT_DIR = "drafts"

def save_draft_locally(title, slug, html_content, meta_title, meta_desc):
    os.makedirs(DRAFT_DIR, exist_ok=True)
    draft = {
        "title":      title,
        "slug":       slug,
        "meta_title": meta_title,
        "meta_desc":  meta_desc,
        "html":       html_content,
        "saved_at":   datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    with open(os.path.join(DRAFT_DIR, f"{slug}.json"), "w", encoding="utf-8") as f:
        json.dump(draft, f, ensure_ascii=False, indent=2)

def load_drafts():
    os.makedirs(DRAFT_DIR, exist_ok=True)
    drafts = []
    for fname in os.listdir(DRAFT_DIR):
        if fname.endswith(".json"):
            with open(os.path.join(DRAFT_DIR, fname), encoding="utf-8") as f:
                drafts.append(json.load(f))
    return sorted(drafts, key=lambda x: x.get("saved_at", ""), reverse=True)

def delete_draft(slug):
    path = os.path.join(DRAFT_DIR, f"{slug}.json")
    if os.path.exists(path):
        os.remove(path)

# ── Word parser ───────────────────────────────────────────────────────────────
def parse_docx(file_bytes):
    result = mammoth.convert_to_html(BytesIO(file_bytes))
    return result.value

def extract_fields(html):
    def extract_field(label, text):
        m = re.search(rf"(?i){label}\s*[:\-]\s*(.+?)(?:<br|</p|</li|\n|$)", text)
        return re.sub('<[^>]+>', '', m.group(1)).strip() if m else ""

    meta_title = extract_field("meta\\s*title",                  html)
    meta_desc  = extract_field("meta\\s*description",            html)
    permalink  = extract_field("(?:permalink|slug)",             html)
    alt_text   = extract_field("image\\s*alt\\s*(?:text|tag)?", html)

    if permalink:
        permalink = clean_slug(permalink)

    clean = html
    for label in ["meta\\s*title", "meta\\s*description",
                  "(?:permalink|slug)", "image\\s*alt\\s*(?:text|tag)?"]:
        clean = re.sub(rf"(?i)<p[^>]*>\s*{label}\s*[:\-].+?</p>", "", clean)
        clean = re.sub(rf"(?i)<li[^>]*>\s*{label}\s*[:\-].+?</li>", "", clean)

    title = "Untitled"
    h1    = re.search(r"<h1[^>]*>(.*?)</h1>", clean, re.IGNORECASE | re.DOTALL)
    if h1:
        title = re.sub('<[^>]+>', '', h1.group(1)).strip()
        clean = clean.replace(h1.group(0), "", 1)

    faq_html  = ""
    faq_match = re.search(
        r"(?i)(<h[2-3][^>]*>.*?(?:faq|frequently\s*asked).*?</h[2-3]>)(.*?)(?=<h[1-3](?!\w)|$)",
        clean, re.DOTALL
    )
    if faq_match:
        faq_html = faq_match.group(0).strip()
        clean    = clean.replace(faq_match.group(0), "")

    body_html = clean.strip()

    if not meta_desc:
        plain     = re.sub('<[^>]+>', '', body_html)
        meta_desc = plain.strip()[:155] + "..."

    return {
        "title":            title,
        "meta_title":       meta_title or title,
        "meta_description": meta_desc,
        "permalink":        permalink or slug_from_title(title),
        "alt_text":         alt_text or "",
        "faq_html":         faq_html,
        "body_html":        body_html,
    }

# ── Session state ─────────────────────────────────────────────────────────────
if "parsed_doc"       not in st.session_state: st.session_state.parsed_doc       = None
if "show_guidelines"  not in st.session_state: st.session_state.show_guidelines  = False
if "previewing_draft" not in st.session_state: st.session_state.previewing_draft = None

# ── Parse on upload ───────────────────────────────────────────────────────────
if uploaded_file and st.session_state.parsed_doc is None:
    with st.spinner("Reading your Word file..."):
        html   = parse_docx(uploaded_file.read())
        fields = extract_fields(html)
        st.session_state.parsed_doc = fields

doc = st.session_state.parsed_doc

# ── Page header ───────────────────────────────────────────────────────────────
col_title, col_test, col_guide = st.columns([5, 1, 1])
with col_title:
    st.markdown("## ✍️ BPA Blog Publishing Agent")
    st.caption("Upload Word file → preview → save draft or publish via FTP.")
with col_test:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("🔌 Test FTP", use_container_width=True):
        if not ftp_host or not ftp_user or not ftp_password:
            st.error("Add FTP credentials first.")
        else:
            with st.spinner("Testing..."):
                ok, msg = test_ftp_connection()
            st.success("✅ Connected!") if ok else st.error(f"❌ {msg}")
with col_guide:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("📖 Guide", use_container_width=True):
        st.session_state.show_guidelines = not st.session_state.show_guidelines

st.divider()

# ── Guidelines ────────────────────────────────────────────────────────────────
if st.session_state.show_guidelines:
    st.markdown("""
<div class="guideline-box">
<h3>📖 How to Structure Your Word Document</h3>
<h4>📋 Meta Fields (top of document, plain text)</h4>
<table>
<tr><th>Field</th><th>Format</th><th>Required?</th></tr>
<tr><td>Meta Title</td><td><code>Meta Title: Your title</code></td><td>✅ Yes</td></tr>
<tr><td>Meta Description</td><td><code>Meta Description: Your description</code></td><td>✅ Yes</td></tr>
<tr><td>Slug</td><td><code>Slug: your-url-slug</code></td><td>✅ Yes</td></tr>
<tr><td>Image Alt Text</td><td><code>Image Alt Text: Description</code></td><td>Optional</td></tr>
</table>
<h4>📝 Blog Title → Heading 1 style in Word</h4>
<h4>📄 Body → Normal paragraph text. Heading 2 / Heading 3 for sections.</h4>
<h4>❓ FAQ → Heading 2 style. Q:/A: or numbered format.</h4>
<pre style="background:#e5e7eb;padding:1rem;border-radius:6px;font-size:0.82rem;line-height:1.8;">
Meta Title: Top 10 Digital Marketing Tips 2024
Meta Description: Discover top digital marketing tips to grow your business.
Slug: top-10-digital-marketing-tips-2024
Image Alt Text: Digital marketing tips infographic

[Heading 1] Top 10 Digital Marketing Tips 2024

Your introduction here...

[Heading 2] FAQ

Q: What is digital marketing?
A: Digital marketing is online promotion of products and services.
</pre>
</div>
""", unsafe_allow_html=True)
    st.divider()

# ── Draft preview mode ────────────────────────────────────────────────────────
if st.session_state.previewing_draft:
    draft = st.session_state.previewing_draft
    st.markdown(f"### 👁️ Previewing: **{draft['title']}**")

    if st.button("← Back to drafts"):
        st.session_state.previewing_draft = None
        st.rerun()

    st.html(f"""
    <div class="blog-preview">
        <h1>{draft['title']}</h1>
        <p style="text-align:center;font-size:0.85rem;color:#888;margin-bottom:1.5rem;">
            {site_url}/blog/{draft['slug']}
        </p>
        <div>{draft['html']}</div>
        <div class="meta-box">
            <strong>🔍 Meta Title:</strong> {draft['meta_title']}<br/>
            <strong>📝 Meta Description:</strong> {draft['meta_desc']}
        </div>
    </div>
    """)

    st.divider()
    st.markdown("### 🚀 Publish this draft?")

    if st.button("🚀 Publish now", type="primary", use_container_width=True):
        if not ftp_host or not ftp_user or not ftp_password:
            st.error("Add FTP credentials in the sidebar.")
        else:
            with st.spinner("Checking .htaccess..."):
                ftp_upload_htaccess()
            with st.spinner(f"Uploading {draft['slug']}.html..."):
                ok, msg = ftp_upload_file(draft['html'], ftp_path, f"{draft['slug']}.html")
            if ok:
                st.success("✅ Blog uploaded!")
                excerpt = re.sub('<[^>]+>', '', draft['html'])
                excerpt = re.sub(r'\s+', ' ', excerpt).strip()[:200] + "..."
                with st.spinner("Updating blog listing..."):
                    ok2, msg2 = update_blog_listing(draft['title'], excerpt, draft['slug'])
                if ok2:
                    st.success("✅ Blog listing updated!")
                else:
                    st.warning(f"⚠️ Listing update failed: {msg2}")
                st.success(f"🎉 Live at: [{site_url}/blog/{draft['slug']}]({site_url}/blog/{draft['slug']})")
                st.balloons()
                delete_draft(draft['slug'])
                st.session_state.previewing_draft = None
                st.rerun()
            else:
                st.error(f"❌ Upload failed: {msg}")

# ── Main content ──────────────────────────────────────────────────────────────
elif doc:
    faq_format = "Auto detect"
    if doc['faq_html']:
        st.markdown("#### ❓ FAQ Format")
        faq_format = st.radio(
            "How is your FAQ structured?",
            ["Auto detect", "Q: / A: format", "Numbered list (1. 2. 3.)"],
            horizontal=True
        )
        st.divider()

    st.markdown("#### ✏️ Review & Edit")
    col1, col2 = st.columns(2)
    with col1:
        edited_slug = st.text_input(
            "🔗 Slug (URL)",
            value=doc['permalink'],
            help=f"Final URL: {site_url}/blog/your-slug"
        )
        edited_alt = st.text_input("🖼️ Image Alt Text", value=doc['alt_text'])
    with col2:
        edited_meta_title = st.text_input("🔍 Meta Title",      value=doc['meta_title'])
        edited_meta_desc  = st.text_area("📝 Meta Description", value=doc['meta_description'], height=100)

    if edited_slug:
        st.caption(f"🔗 Final URL: `{site_url}/blog/{clean_slug(edited_slug)}`")

    st.divider()

    tab1, tab2, tab3 = st.tabs(["👁️ Full Preview", "📋 Post Details", "🔧 HTML Code"])

    with tab1:
        faq_preview = ""
        if doc['faq_html']:
            pairs = parse_faq_pairs(doc['faq_html'], faq_format)
            items = "".join(
                f'<div class="faq-item"><p class="faq-q"><strong>Q: {q}</strong></p><p class="faq-a">A: {a}</p></div>'
                for q, a in pairs
            )
            faq_preview = f'<div class="faq-section"><h2>Frequently Asked Questions</h2>{items}</div>'

        st.html(f"""
        <div class="blog-preview">
            <h1>{doc['title']}</h1>
            <p style="text-align:center;font-size:0.85rem;color:#888;margin-bottom:1.5rem;">
                📅 {datetime.now().strftime("%B %d, %Y")} &nbsp;·&nbsp;
                🔗 {site_url}/blog/{clean_slug(edited_slug)}
            </p>
            {doc['body_html']}
            {faq_preview}
            <div class="meta-box">
                <strong>🔍 Meta Title:</strong> {edited_meta_title}<br/>
                <strong>📝 Meta Description:</strong> {edited_meta_desc}<br/>
                <strong>🖼️ Alt Text:</strong> {edited_alt or '—'}
            </div>
        </div>
        """)

    with tab2:
        c1, c2 = st.columns(2)
        with c1:
            st.markdown(f"🏷️ **Title:** {doc['title']}")
            st.markdown(f"🔗 **Slug:** `{clean_slug(edited_slug)}`")
            st.markdown(f"🖼️ **Alt text:** {edited_alt or '—'}")
        with c2:
            st.markdown(f"🔍 **Meta title:** {edited_meta_title}")
            st.markdown(f"📝 **Meta desc:** {edited_meta_desc}")
            st.markdown(f"❓ **FAQ:** {'✅ Yes' if doc['faq_html'] else '❌ No'}")
        if doc['faq_html']:
            schema = faq_to_schema(doc['faq_html'], faq_format)
            if schema:
                with st.expander("🔧 FAQ Schema (JSON-LD)"):
                    st.code(schema, language="json")

    with tab3:
        schema_json = faq_to_schema(doc['faq_html'], faq_format) if doc['faq_html'] else ""
        final_html  = generate_blog_html(
            title=doc['title'],         body_html=doc['body_html'],
            faq_html=doc['faq_html'],   meta_title=edited_meta_title,
            meta_desc=edited_meta_desc, schema_json=schema_json,
            permalink=clean_slug(edited_slug), site_url=site_url,
            faq_fmt=faq_format
        )
        st.code(final_html, language="html")

    st.divider()
    st.markdown("### 🚀 What would you like to do?")

    col_a, col_b = st.columns(2)

    with col_a:
        if st.button("🚀 Publish now", use_container_width=True, type="primary"):
            if not ftp_host or not ftp_user or not ftp_password:
                st.error("Add FTP credentials in the sidebar.")
            else:
                final_slug   = clean_slug(edited_slug) or slug_from_title(doc["title"])
                schema_json  = faq_to_schema(doc["faq_html"], faq_format) if doc["faq_html"] else ""
                html_content = generate_blog_html(
                    title=doc['title'],         body_html=doc['body_html'],
                    faq_html=doc['faq_html'],   meta_title=edited_meta_title,
                    meta_desc=edited_meta_desc, schema_json=schema_json,
                    permalink=final_slug,        site_url=site_url,
                    faq_fmt=faq_format
                )
                with st.spinner("Checking .htaccess..."):
                    ftp_upload_htaccess()
                with st.spinner(f"Uploading {final_slug}.html..."):
                    ok, msg = ftp_upload_file(html_content, ftp_path, f"{final_slug}.html")
                if ok:
                    st.success("✅ Blog uploaded!")
                    excerpt = re.sub('<[^>]+>', '', doc['body_html'])
                    excerpt = re.sub(r'\s+', ' ', excerpt).strip()[:200] + "..."
                    with st.spinner("Updating blog listing..."):
                        ok2, msg2 = update_blog_listing(doc['title'], excerpt, final_slug)
                    if ok2:
                        st.success("✅ Blog listing updated!")
                    else:
                        st.warning(f"⚠️ Listing update failed: {msg2}")
                    st.success(f"🎉 Live at: [{site_url}/blog/{final_slug}]({site_url}/blog/{final_slug})")
                    st.balloons()
                    st.session_state.parsed_doc = None
                else:
                    st.error(f"❌ Upload failed: {msg}")

    with col_b:
        if st.button("💾 Save as draft", use_container_width=True):
            final_slug   = clean_slug(edited_slug) or slug_from_title(doc["title"])
            schema_json  = faq_to_schema(doc["faq_html"], faq_format) if doc["faq_html"] else ""
            html_content = generate_blog_html(
                title=doc['title'],         body_html=doc['body_html'],
                faq_html=doc['faq_html'],   meta_title=edited_meta_title,
                meta_desc=edited_meta_desc, schema_json=schema_json,
                permalink=final_slug,        site_url=site_url,
                faq_fmt=faq_format
            )
            save_draft_locally(doc['title'], final_slug, html_content,
                               edited_meta_title, edited_meta_desc)
            st.success("💾 Draft saved! See below to preview and publish.")
            st.session_state.parsed_doc = None

else:
    if not st.session_state.previewing_draft:
        st.info("👈 Upload your Word file in the sidebar to get started, or click 📖 Guide.")

# ── Drafts section ────────────────────────────────────────────────────────────
st.divider()
drafts = load_drafts()
st.markdown(f"### 💾 Saved Drafts ({len(drafts)})")

if not drafts:
    st.caption("No drafts saved yet.")
else:
    for d in drafts:
        c1, c2, c3, c4 = st.columns([4, 2, 1, 1])
        with c1:
            st.markdown(f"**{d['title']}**")
            st.caption(f"🔗 /blog/{d['slug']} &nbsp;·&nbsp; 💾 {d['saved_at']}")
        with c2:
            st.caption(f"🔍 {d['meta_title'][:40]}...")
        with c3:
            if st.button("👁️ Preview", key=f"prev_{d['slug']}"):
                st.session_state.previewing_draft = d
                st.rerun()
        with c4:
            if st.button("🗑️ Delete", key=f"del_{d['slug']}"):
                delete_draft(d['slug'])
                st.rerun()