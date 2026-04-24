const express = require('express');
const cors    = require('cors');
const PptxGenJS = require('pptxgenjs');
const path    = require('path');
const fs      = require('fs');

const app  = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: '10mb' }));

// ── NOVUS BRAND COLORS (from Novus_Master_Slide_Deck_v3 + Branding_Packet) ──
const C = {
  darkNavy:  '05104F',   // deepest navy background
  midBlue:   '01528B',   // pill/card blue
  accentBlue:'8FAADC',   // light blue accents
  red:       'DC2218',   // primary red
  white:     'FFFFFF',
  offWhite:  'FDFDFD',
  darkText:  '0D2342',
  grayText:  '656669',
};

// ── LOGO as base64 ────────────────────────────────────────────────────────────
const LOGO_PATH = path.join(__dirname, 'novus_logo.png');
const BG_PATH   = path.join(__dirname, 'novus_bg.png');

// ── HEALTH CHECK ──────────────────────────────────────────────────────────────
app.get('/', (req, res) => {
  res.json({ status: 'Novus PPTX Server running', version: '1.0.0' });
});

// ── GENERATE ENDPOINT ─────────────────────────────────────────────────────────
app.post('/generate', async (req, res) => {
  try {
    const { deckTitle, company, services, slides } = req.body;

    if (!slides || !Array.isArray(slides) || slides.length === 0) {
      return res.status(400).json({ error: 'slides array is required' });
    }

    const pptx = new PptxGenJS();

    // Slide dimensions — widescreen 16:9
    pptx.layout = 'LAYOUT_WIDE';

    // ── MASTER LAYOUT ─────────────────────────────────────────────────────────
    pptx.defineSlideMaster({
      title: 'NOVUS_MASTER',
      background: { color: C.darkNavy },
      objects: [
        // Background image (network pattern)
        ...(fs.existsSync(BG_PATH) ? [{
          image: { x: 0, y: 0, w: '100%', h: '100%', path: BG_PATH, sizing: { type: 'cover' } }
        }] : []),
        // Logo top left
        ...(fs.existsSync(LOGO_PATH) ? [{
          image: { x: 0.25, y: 0.15, w: 1.4, h: 0.35, path: LOGO_PATH }
        }] : []),
      ],
      slideNumber: { x: 9.5, y: 7.0, color: C.accentBlue, fontFace: 'Montserrat', fontSize: 9 }
    });

    // ── GENERATE EACH SLIDE ───────────────────────────────────────────────────
    slides.forEach((slide, idx) => {
      const isCover  = idx === 0;
      const isClosing = idx === slides.length - 1;
      const s = pptx.addSlide({ masterName: 'NOVUS_MASTER' });

      if (isCover) {
        buildCoverSlide(s, slide, company, deckTitle);
      } else if (isClosing) {
        buildClosingSlide(s, slide, company);
      } else {
        buildContentSlide(s, slide, idx + 1);
      }
    });

    // ── WRITE TO BUFFER ───────────────────────────────────────────────────────
    const filename = `Novus_${(company || 'Client').replace(/\s+/g, '_')}_Sales_Deck.pptx`;
    const buffer = await pptx.write({ outputType: 'nodebuffer' });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Access-Control-Expose-Headers', 'Content-Disposition');
    res.send(buffer);

  } catch (err) {
    console.error('Error generating PPTX:', err);
    res.status(500).json({ error: err.message });
  }
});

// ── SLIDE BUILDERS ────────────────────────────────────────────────────────────

function buildCoverSlide(s, slide, company, deckTitle) {
  // Dark overlay for readability
  s.addShape('rect', {
    x: 0, y: 0, w: '100%', h: '100%',
    fill: { color: C.darkNavy, transparency: 15 },
    line: { color: C.darkNavy, width: 0 }
  });

  // Red accent bar
  s.addShape('rect', {
    x: 0, y: 6.8, w: '100%', h: 0.1,
    fill: { color: C.red },
    line: { color: C.red }
  });

  // Main headline
  s.addText(slide.headline || deckTitle || `${company} Sales Presentation`, {
    x: 0.5, y: 1.8, w: 8.5, h: 1.8,
    fontSize: 40, fontFace: 'Montserrat', bold: true,
    color: C.white, align: 'left', valign: 'middle',
    wrap: true
  });

  // Subheading
  if (slide.subheading) {
    s.addText(slide.subheading, {
      x: 0.5, y: 3.7, w: 7.5, h: 0.5,
      fontSize: 18, fontFace: 'Open Sans',
      color: C.accentBlue, align: 'left', bold: false
    });
  }

  // Tagline
  s.addText('Where Energy Expertise Meets Data, AI, & Technology', {
    x: 0.5, y: 6.3, w: 7.0, h: 0.35,
    fontSize: 11, fontFace: 'Open Sans', italic: true,
    color: C.accentBlue, align: 'left'
  });
}

function buildClosingSlide(s, slide, company) {
  // Dark overlay
  s.addShape('rect', {
    x: 0, y: 0, w: '100%', h: '100%',
    fill: { color: C.darkNavy, transparency: 10 },
    line: { color: C.darkNavy, width: 0 }
  });

  // Red accent line
  s.addShape('rect', {
    x: 0.5, y: 3.2, w: 0.6, h: 0.08,
    fill: { color: C.red },
    line: { color: C.red }
  });

  // Headline
  s.addText(slide.headline || `Let's Get Started`, {
    x: 0.5, y: 2.2, w: 9.0, h: 1.0,
    fontSize: 36, fontFace: 'Montserrat', bold: true,
    color: C.white, align: 'left'
  });

  // Body
  if (slide.body) {
    s.addText(slide.body, {
      x: 0.5, y: 3.5, w: 7.5, h: 1.0,
      fontSize: 16, fontFace: 'Open Sans',
      color: C.accentBlue, align: 'left', wrap: true
    });
  }

  // Contact info
  s.addText('novusconsulting.com  |  405-315-6223  |  Oklahoma City, OK', {
    x: 0.5, y: 6.2, w: 9.0, h: 0.3,
    fontSize: 11, fontFace: 'Open Sans',
    color: C.accentBlue, align: 'left'
  });

  // Values
  s.addText('Professionalism  ·  Innovation  ·  Integrity  ·  Partnership', {
    x: 0.5, y: 6.55, w: 9.0, h: 0.25,
    fontSize: 10, fontFace: 'Open Sans', italic: true,
    color: `${C.accentBlue}99`, align: 'left'
  });
}

function buildContentSlide(s, slide, slideNum) {
  // Subtle dark overlay
  s.addShape('rect', {
    x: 0, y: 0, w: '100%', h: '100%',
    fill: { color: C.darkNavy, transparency: 20 },
    line: { color: C.darkNavy, width: 0 }
  });

  // Red pipe accent before title
  s.addShape('rect', {
    x: 0.35, y: 0.72, w: 0.06, h: 0.5,
    fill: { color: C.red },
    line: { color: C.red }
  });

  // Slide title
  s.addText(slide.headline || slide.title || '', {
    x: 0.5, y: 0.65, w: 8.5, h: 0.6,
    fontSize: 24, fontFace: 'Montserrat', bold: true,
    color: C.white, align: 'left', valign: 'middle'
  });

  // Horizontal rule
  s.addShape('line', {
    x: 0.35, y: 1.3, w: 9.3, h: 0,
    line: { color: C.midBlue, width: 1.5, transparency: 40 }
  });

  // Subheading
  if (slide.subheading) {
    s.addText(slide.subheading, {
      x: 0.35, y: 1.4, w: 9.0, h: 0.35,
      fontSize: 14, fontFace: 'Open Sans', bold: true,
      color: C.accentBlue, align: 'left'
    });
  }

  // Body copy
  const bodyY = slide.subheading ? 1.85 : 1.5;
  if (slide.body) {
    s.addText(slide.body, {
      x: 0.35, y: bodyY, w: 9.0, h: 0.7,
      fontSize: 13, fontFace: 'Open Sans',
      color: C.offWhite, align: 'left',
      wrap: true, valign: 'top'
    });
  }

  // Bullet points as pill-style boxes (matching master deck v3)
  const bullets = (slide.bullets || []).filter(Boolean);
  if (bullets.length > 0) {
    const startY = slide.body ? bodyY + 0.85 : bodyY + 0.1;
    const maxBullets = Math.min(bullets.length, 5);
    const bulletH  = Math.min(0.7, (6.8 - startY) / maxBullets - 0.08);

    bullets.slice(0, maxBullets).forEach((bullet, i) => {
      const by = startY + i * (bulletH + 0.1);

      // Pill background
      s.addShape('roundRect', {
        x: 0.35, y: by, w: 9.1, h: bulletH,
        rectRadius: 0.15,
        fill: { color: C.midBlue, transparency: 55 },
        line: { color: C.accentBlue, width: 0.75, transparency: 50 }
      });

      // Bullet text
      s.addText(`›  ${bullet}`, {
        x: 0.5, y: by + 0.05, w: 8.8, h: bulletH - 0.1,
        fontSize: 12, fontFace: 'Open Sans',
        color: C.offWhite, align: 'left', valign: 'middle',
        wrap: true
      });
    });
  }

  // Speaker note
  if (slide.speakerNote) {
    s.addNotes(slide.speakerNote);
  }
}

// ── START SERVER ──────────────────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`Novus PPTX Server running on port ${PORT}`);
});
