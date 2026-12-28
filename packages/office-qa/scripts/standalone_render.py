"""Optional PDF evidence for the standalone CLI. The DSH package uses the native Kit renderer."""
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape
from layout import compact
from package_check import MIB, NS, digest, require


def render(a):
    if a.blocked or a.unsafe:
        a.report['render'] = {'status': 'blocked'}
        return
    try:
        import pymupdf
        binary = shutil.which('soffice')
        require(binary, '需要本地 LibreOffice（soffice）')
        with TemporaryDirectory(prefix='office-qa-') as folder:
            root = Path(folder).resolve()
            src = root / ('source.' + a.kind)
            src.write_bytes(a.data)
            env = os.environ.copy()
            env['XDG_CACHE_HOME'] = str(root / 'cache')
            if os.sys.platform == 'darwin' and not env.get('FONTCONFIG_FILE'):
                # Match the OfficeSDK slide preview's private macOS fontconfig.
                dirs = [Path.home() / 'Library/Fonts', Path('/System/Library/Fonts/Supplemental'),
                        Path('/Library/Fonts')]
                config = root / 'fonts.conf'
                config.write_text('<fontconfig>' + ''.join('<dir>' + escape(str(d)) + '</dir>'
                                  for d in dirs if d.is_dir()) + '<cachedir>' + escape(str(root / 'cache'))
                                  + '</cachedir></fontconfig>', encoding='utf-8')
                env['FONTCONFIG_FILE'] = str(config)
            command = [binary, '-env:UserInstallation=' + (root / 'profile').as_uri(),
                       '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', str(root), str(src)]
            subprocess.run(command, cwd=root, env=env, check=True, timeout=60,
                           stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            pdf = root / 'source.pdf'
            require(pdf.exists() and 0 < pdf.stat().st_size <= 64*MIB, '未生成可用的 PDF')
            with pymupdf.open(pdf) as doc:
                require(0 < len(doc) <= 200, '渲染范围限 1–200 页')
                previews = []
                for page in doc:
                    # A style-only repair must produce the same rendered worksheet.
                    # Limit raster work to a bounded preview, even for custom paper sizes.
                    if a.kind == 'xlsx':
                        scale = min(1.0, 1200 / max(1, page.rect.width, page.rect.height))
                        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
                        previews.append([pix.width, pix.height, digest(pix.samples)])
                    words = compact(page.get_text())
                    a.pages.append((words, not words and not page.get_images() and not page.get_drawings()))
                if a.kind == 'pptx':
                    require(len(doc) == len(a.root.findall('p:sldIdLst/p:sldId', NS)),
                            '导出页数与幻灯片数不一致，可能含隐藏页')
            a.pdf = pdf.read_bytes()
            a.report['render'] = dict(status='rendered', engine='LibreOffice', pages=len(a.pages),
                                      pdfSha256=digest(a.pdf),
                                      blankPages=[i for i, (_, blank) in enumerate(a.pages, 1) if blank])
            if previews:
                a.report['render']['sheetPreviews'] = previews
    except (ImportError, OSError, RuntimeError, ValueError, subprocess.SubprocessError) as exc:
        a.pages = []
        a.report['render'] = dict(status='failed', reason=str(exc)[:220])
        a.note('未取得可核对的渲染结果。')
