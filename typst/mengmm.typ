// mengmm.typ - Mengmm Pure-Native Typst Presentation Theme
// Zero external dependencies (Typst >= 0.12)
// Mirrors latex/Mengmm.sty and pptx/ (7 themes x 3 depths + custom color, 16:9 / 4:3, multi-position logos)

// ============================================================
// 1. 7 色系 × 3 深度档位标准色表（与 latex/ 与 pptx/ 完全一致）
// ============================================================
#let mengmm-themes = (
  blue: (
    light: "#2B4C8C",
    standard: "#191970",
    deep: "#0F144A",
  ),
  red: (
    light: "#B3261E",
    standard: "#8C1515",
    deep: "#5E0D0D",
  ),
  purple: (
    light: "#82318E",
    standard: "#660874",
    deep: "#43054D",
  ),
  black: (
    light: "#454545",
    standard: "#262626",
    deep: "#141414",
  ),
  brown: (
    light: "#7C4D2B",
    standard: "#5C3317",
    deep: "#3D210E",
  ),
  green: (
    light: "#2E6F5E",
    standard: "#1B4D3E",
    deep: "#103227",
  ),
  teal: (
    light: "#1D6F82",
    standard: "#0F4C5C",
    deep: "#09313C",
  ),
)

#let resolve-palette(theme: "blue", depth: "standard", custom-color: none) = {
  let primary = if custom-color != none {
    if type(custom-color) == str { rgb(custom-color) } else { custom-color }
  } else {
    assert(theme in mengmm-themes, message: "Unknown Mengmm theme: " + str(theme))
    let shades = mengmm-themes.at(theme)
    assert(depth in shades, message: "Unknown Mengmm depth: " + str(depth))
    rgb(shades.at(depth))
  }
  (
    primary: primary,
    secondary: color.mix((primary, 75%), (black, 25%), space: rgb),
    dark: color.mix((primary, 50%), (black, 50%), space: rgb),
    tint: color.mix((primary, 10%), (white, 90%), space: rgb),
    border: color.mix((primary, 25%), (white, 75%), space: rgb),
    text: rgb("#1A1A1A"),
    muted: rgb("#555555"),
    white: white,
  )
}

// ============================================================
// 2. 内部状态与辅助工具
// ============================================================
#let _cfg = state("mengmm-cfg", none)
#let _sec-counter = state("mengmm-sec-idx", 0)
#let _subsec-counter = state("mengmm-subsec-idx", 0)
#let _subsubsec-counter = state("mengmm-subsubsec-idx", 0)
#let _cur-sec = state("mengmm-cur-sec", none)
#let _cur-subsec = state("mengmm-cur-subsec", none)
#let _cur-subsubsec = state("mengmm-cur-subsubsec", none)

#let _render-logo(src, height: 1cm) = {
  if src == none {
    none
  } else if type(src) == str {
    image(src, height: height, fit: "contain")
  } else {
    box(height: height, src)
  }
}

#let _alpha-label(n) = {
  let letters = ("a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m",
                 "n", "o", "p", "q", "r", "s", "t", "u", "v", "w", "x", "y", "z")
  if n >= 1 and n <= letters.len() { letters.at(n - 1) } else { str(n) }
}

// 顶部 smoothbars 导航栏
#let _smoothbars-header(cfg, palette) = context {
  let cur-page = here().page()
  let all-sections = query(<mengmm-section>)
  let all-slides = query(<mengmm-slide>)
  let cur-slide = all-slides.find(m => m.location().page() == cur-page)
  let active-sec-idx = if cur-slide != none { cur-slide.value.sec-idx } else { -1 }
  let has-frametitle = cur-slide != none and cur-slide.value.has-title

  block(
    width: 100%,
    height: 100%,
    spacing: 0pt,
    above: 0pt,
    below: 0pt,
    {
      block(
        width: 100%,
        height: if has-frametitle { 100% } else { 100% - 2.2pt },
        fill: palette.dark,
        inset: (x: 0.55cm, top: 0.14cm, bottom: 0.10cm),
        spacing: 0pt,
        if all-sections.len() > 0 {
          grid(
            columns: (1fr,) * all-sections.len(),
            column-gutter: 0.35cm,
            align: left + horizon,
            ..all-sections.map(sec => {
              let s-idx = sec.value.idx
              let s-name = sec.value.name
              let sec-slides = all-slides.filter(sl => sl.value.sec-idx == s-idx)
              let is-active = s-idx == active-sec-idx
              let label-color = if is-active { white } else { white.transparentize(48%) }
              let target-loc = if sec-slides.len() > 0 { sec-slides.first().location() } else { sec.location() }
              stack(
                dir: ttb,
                spacing: 2.8pt,
                link(target-loc, text(
                  size: 8pt,
                  weight: if is-active { "semibold" } else { "regular" },
                  fill: label-color,
                  s-name,
                )),
                stack(
                  dir: ltr,
                  spacing: 2.2pt,
                  ..sec-slides.map(sl => {
                    let is-cur = sl.location().page() == cur-page
                    link(sl.location(), circle(
                      radius: 2.1pt,
                      fill: if is-cur { white } else { none },
                      stroke: 0.65pt + if is-cur { white } else { white.transparentize(38%) },
                    ))
                  })
                )
              )
            })
          )
        }
      )
      if not has-frametitle {
        rect(
          width: 100%,
          height: 2.2pt,
          fill: gradient.linear(angle: 90deg, palette.dark.transparentize(40%), white.transparentize(100%)),
        )
      }
    }
  )
}

// 双行页脚（作者 / 小节 / 机构 + 题目 / 子小节 / 页码）
#let _footline(cfg, palette) = context {
  let cur-page = here().page()
  let total-pages = counter(page).final().first()
  let all-slides = query(<mengmm-slide>)
  let cur-slide = all-slides.find(m => m.location().page() == cur-page)
  let subsec-text = if cur-slide != none and cur-slide.value.subsec != none {
    str(cur-slide.value.subsec.idx) + ". " + cur-slide.value.subsec.name
  } else { "" }
  let subsubsec-text = if cur-slide != none and cur-slide.value.subsubsec != none {
    _alpha-label(cur-slide.value.subsubsec.idx) + ". " + cur-slide.value.subsubsec.name
  } else { "" }

  block(
    width: 100%,
    height: 100%,
    spacing: 0pt,
    above: 0pt,
    below: 0pt,
    stack(
      dir: ttb,
      spacing: 0pt,
      // 第一行：primary（左：作者，中：小节，右：机构）
      block(
        width: 100%,
        height: 0.48cm,
        fill: palette.primary,
        inset: (x: 0.55cm),
        align(horizon, grid(
          columns: (1fr, 1.4fr, 1fr),
          align: (left, center, right),
          text(size: 8.5pt, fill: white, cfg.short-author),
          text(size: 8.5pt, fill: white, subsec-text),
          text(size: 8.5pt, fill: white, cfg.short-institute),
        ))
      ),
      // 第二行：dark（左：题目，中：子小节，右：页码）
      block(
        width: 100%,
        height: 0.48cm,
        fill: palette.dark,
        inset: (x: 0.55cm),
        align(horizon, grid(
          columns: (1fr, 1.4fr, 1fr),
          align: (left, center, right),
          text(size: 8.5pt, fill: white, cfg.short-title),
          text(size: 8.5pt, fill: white, subsubsec-text),
          text(size: 8.5pt, fill: white, str(cur-page) + " " + cfg.frame-separator + " " + str(total-pages)),
        ))
      ),
    )
  )
}

// 背景层 Logo（封面四角 + 正文角标/半透明水印）
#let _background-logo(cfg) = context {
  if cfg.logo == none { return }
  let cur-page = here().page()
  let kinds = query(<mengmm-page-kind>)
  let cur-kind-m = kinds.find(m => m.location().page() == cur-page)
  let kind = if cur-kind-m != none { cur-kind-m.value } else { "content" }

  if kind == "cover" {
    let pos = cfg.cover-logo-pos
    let h = cfg.cover-logo-height
    if pos == "top-left" {
      place(top + left, dx: 0.65cm, dy: 1.25cm, _render-logo(cfg.logo, height: h))
    } else if pos == "top-right" {
      place(top + right, dx: -0.65cm, dy: 1.25cm, _render-logo(cfg.logo, height: h))
    } else if pos == "bottom-left" {
      place(bottom + left, dx: 0.65cm, dy: -1.30cm, _render-logo(cfg.logo, height: h))
    } else if pos == "bottom-right" {
      place(bottom + right, dx: -0.65cm, dy: -1.30cm, _render-logo(cfg.logo, height: h))
    }
  } else if kind == "content" {
    let pos = cfg.content-logo-pos
    let h = cfg.content-logo-height
    if pos == "top-right" {
      place(top + right, dx: -0.65cm, dy: 2.35cm, _render-logo(cfg.logo, height: h))
    } else if pos == "bottom-right" {
      place(bottom + right, dx: -0.65cm, dy: -1.25cm, _render-logo(cfg.logo, height: h))
    } else if pos == "bottom-left" {
      place(bottom + left, dx: 0.65cm, dy: -1.25cm, _render-logo(cfg.logo, height: h))
    } else if pos == "watermark" {
      let veil-alpha = calc.clamp(cfg.watermark-opacity, 0.0, 1.0) * 100%
      place(center + horizon, dy: 0.2cm, _render-logo(cfg.logo, height: 6.8cm))
      // 使用纯原生白色半透明遮罩实现跨格式（PNG/SVG/JPG）水印透明度
      place(top + left, dy: 1.05cm, rect(
        width: 100%,
        height: 100% - 2.05cm,
        fill: white.transparentize(veil-alpha),
      ))
    }
  }
}

// ============================================================
// 3. 全局主题入口函数
// ============================================================
#let mengmm-theme(
  title: "题目",
  subtitle: none,
  subtitle2: none,
  subtitle3: none,
  subtitle4: none,
  subtitle5: none,
  author: "作者",
  presenter: none,
  institute: "机构",
  date: datetime.today().display("[year]年[month]月[day]日"),
  short-title: auto,
  short-author: auto,
  short-institute: auto,
  aspect-ratio: "16-9",
  theme: "blue",
  depth: "standard",
  custom-color: none,
  font: auto,
  font-size: 13.5pt,
  cover-note: none,
  logo: none,
  header-logo: none,
  cover-logo-pos: "bottom-center",
  content-logo-pos: "header-right",
  cover-logo-height: 1.2cm,
  content-logo-height: 0.68cm,
  watermark-opacity: 0.08,
  frame-separator: "/",
  body,
) = {
  let valid-ratios = ("16-9", "4-3")
  assert(aspect-ratio in valid-ratios, message: "aspect-ratio must be '16-9' or '4-3'")
  let valid-cover-pos = ("bottom-center", "top-center", "top-left", "top-right", "bottom-left", "bottom-right", "none")
  assert(cover-logo-pos in valid-cover-pos, message: "Invalid cover-logo-pos: " + str(cover-logo-pos))
  let valid-content-pos = ("header-right", "top-right", "bottom-right", "bottom-left", "watermark", "none")
  assert(content-logo-pos in valid-content-pos, message: "Invalid content-logo-pos: " + str(content-logo-pos))

  let palette = resolve-palette(theme: theme, depth: depth, custom-color: custom-color)
  let page-width = if aspect-ratio == "16-9" { 25.4cm } else { 19.05cm }
  let page-height = 14.2875cm
  let default-fonts = (
    "PingFang SC",
    "Hiragino Sans GB",
    "Noto Sans CJK SC",
    "Source Han Sans SC",
    "Microsoft YaHei",
    "Heiti SC",
    "Libertinus Sans",
  )
  let resolved-font = if font == auto { default-fonts } else { font }

  let cfg = (
    title: title,
    subtitle: subtitle,
    subtitle2: subtitle2,
    subtitle3: subtitle3,
    subtitle4: subtitle4,
    subtitle5: subtitle5,
    author: author,
    presenter: presenter,
    institute: institute,
    date: date,
    short-title: if short-title == auto { title } else { short-title },
    short-author: if short-author == auto {
      if presenter != none { presenter } else if author != none { author } else { "" }
    } else { short-author },
    short-institute: if short-institute == auto {
      if institute != none { institute } else { "" }
    } else { short-institute },
    aspect-ratio: aspect-ratio,
    palette: palette,
    font-size: font-size,
    cover-note: cover-note,
    logo: logo,
    header-logo: header-logo,
    cover-logo-pos: cover-logo-pos,
    content-logo-pos: content-logo-pos,
    cover-logo-height: cover-logo-height,
    content-logo-height: content-logo-height,
    watermark-opacity: watermark-opacity,
    frame-separator: frame-separator,
  )

  _cfg.update(cfg)

  let doc-author = if type(presenter) == str {
    presenter
  } else if type(author) == str {
    author
  } else {
    ""
  }
  set document(title: if type(title) == str { title } else { "" }, author: doc-author)
  set page(
    width: page-width,
    height: page-height,
    margin: (top: 0.92cm, bottom: 0.96cm, left: 0pt, right: 0pt),
    header-ascent: 0pt,
    footer-descent: 0pt,
    header: _smoothbars-header(cfg, palette),
    footer: _footline(cfg, palette),
    background: _background-logo(cfg),
  )

  set text(
    font: resolved-font,
    size: font-size,
    fill: palette.text,
    lang: "zh",
  )

  set par(leading: 0.72em)

  // 复刻 Beamer circles 内层主题：圆点列表与圆形白字编号
  set list(
    indent: 0.6em,
    body-indent: 0.55em,
    spacing: 0.75em,
    marker: (
      box(baseline: -1.8pt, circle(radius: 2.6pt, fill: palette.primary)),
      box(baseline: -1.4pt, circle(radius: 2.0pt, fill: palette.secondary)),
      box(baseline: -1.1pt, circle(radius: 1.5pt, fill: palette.dark)),
    ),
  )

  set enum(
    indent: 0.6em,
    body-indent: 0.55em,
    spacing: 0.75em,
    numbering: n => box(
      baseline: 1.8pt,
      circle(
        radius: 6pt,
        fill: palette.primary,
        inset: 0pt,
        align(center + horizon, text(fill: white, size: 8.5pt, weight: "bold", str(n))),
      ),
    ),
  )

  show link: it => {
    if type(it.dest) == str {
      text(fill: palette.primary, it)
    } else {
      it
    }
  }

  show raw.where(block: true): it => block(
    width: 100%,
    fill: rgb("#F8F9FC"),
    stroke: (left: 2.5pt + palette.primary, rest: 0.6pt + palette.border),
    radius: 2pt,
    inset: 0.65em,
    text(size: 10.5pt, it),
  )

  body
}

// ============================================================
// 4. 章节与页面结构函数
// ============================================================
#let section(name) = {
  _sec-counter.update(n => n + 1)
  _subsec-counter.update(0)
  _subsubsec-counter.update(0)
  _cur-subsec.update(none)
  _cur-subsubsec.update(none)
  context {
    let idx = _sec-counter.get()
    _cur-sec.update((idx: idx, name: name))
    [#metadata((idx: idx, name: name)) <mengmm-section>]
  }
}

#let subsection(name) = {
  _subsec-counter.update(n => n + 1)
  _subsubsec-counter.update(0)
  _cur-subsubsec.update(none)
  context {
    let idx = _subsec-counter.get()
    _cur-subsec.update((idx: idx, name: name))
  }
}

#let subsubsection(name) = {
  _subsubsec-counter.update(n => n + 1)
  context {
    let idx = _subsubsec-counter.get()
    _cur-subsubsec.update((idx: idx, name: name))
  }
}

// 封面页
#let title-slide() = {
  pagebreak(weak: true)
  [#metadata("cover") <mengmm-page-kind>]
  context {
    let cfg = _cfg.get()
    let palette = cfg.palette
    let show-top-logo = cfg.logo != none and cfg.cover-logo-pos == "top-center"
    let show-bottom-logo = cfg.logo != none and cfg.cover-logo-pos == "bottom-center"

    let extra-subtitles = (
      (val: cfg.subtitle2, size: 11.5pt, alpha: 18%),
      (val: cfg.subtitle3, size: 11pt, alpha: 24%),
      (val: cfg.subtitle4, size: 10.5pt, alpha: 28%),
      (val: cfg.subtitle5, size: 10.5pt, alpha: 28%),
    ).filter(item => item.val != none and item.val != "")

    block(
      width: 100%,
      height: 100%,
      inset: (x: 1.5cm, y: 0.8cm),
      align(center + horizon, stack(
        dir: ttb,
        spacing: 0.55cm,
        ..if show-top-logo { (_render-logo(cfg.logo, height: cfg.cover-logo-height),) } else { () },
        block(
          width: 100%,
          fill: palette.primary,
          inset: (x: 1.0cm, y: 0.65cm),
          radius: 1.5pt,
          align(center, stack(
            dir: ttb,
            spacing: 0.30cm,
            text(size: 23pt, weight: "semibold", fill: white, cfg.title),
            ..if cfg.subtitle != none and cfg.subtitle != "" {
              (text(size: 14.5pt, fill: white.transparentize(6%), cfg.subtitle),)
            } else { () },
            ..if extra-subtitles.len() > 0 {
              (
                pad(
                  top: 0.14cm,
                  stack(
                    dir: ttb,
                    spacing: 0.18cm,
                    ..extra-subtitles.map(item => text(
                      size: item.size,
                      fill: white.transparentize(item.alpha),
                      item.val,
                    )),
                  ),
                ),
              )
            } else { () },
          ))
        ),
        0.72cm,
        ..if cfg.presenter != none {
          (
            ..if cfg.author != none and cfg.author != "" {
              (text(size: 12pt, fill: palette.muted, cfg.author),)
            } else { () },
            ..if cfg.institute != none and cfg.institute != "" {
              (text(size: 11.5pt, fill: palette.muted, cfg.institute),)
            } else { () },
            0.38cm,
            text(size: calc.max(15pt, cfg.font-size), fill: palette.text, cfg.presenter),
          )
        } else {
          (
            ..if cfg.author != none and cfg.author != "" {
              (text(size: calc.max(15pt, cfg.font-size), fill: palette.text, cfg.author),)
            } else { () },
            ..if cfg.institute != none and cfg.institute != "" {
              (text(size: calc.max(12pt, cfg.font-size * 0.85), fill: palette.muted, cfg.institute),)
            } else { () },
          )
        },
        ..if cfg.cover-note != none {
          (text(size: 11pt, fill: palette.muted, cfg.cover-note),)
        } else { () },
        ..if cfg.date != none and cfg.date != "" {
          (text(size: calc.max(13pt, cfg.font-size * 0.9), fill: palette.text, cfg.date),)
        } else { () },
        ..if show-bottom-logo { (v(0.22cm), _render-logo(cfg.logo, height: cfg.cover-logo-height)) } else { () },
      ))
    )
  }
}

// 目录页（复刻 circles 编号样式 + 点击跳转）
#let outline-slide(title: none) = {
  pagebreak(weak: true)
  [#metadata("outline") <mengmm-page-kind>]
  context {
    let cfg = _cfg.get()
    let palette = cfg.palette
    let sections = query(<mengmm-section>)
    let slides = query(<mengmm-slide>)

    block(
      width: 100%,
      height: 100%,
      spacing: 0pt,
      stack(
        dir: ttb,
        spacing: 0pt,
        ..if title != none {
          (
            block(
              width: 100%,
              fill: palette.primary,
              inset: (x: 0.85cm, y: 0.32cm),
              text(size: calc.max(17pt, cfg.font-size * 1.15), weight: "semibold", fill: white, title),
            ),
            rect(
              width: 100%,
              height: 2.2pt,
              fill: gradient.linear(angle: 90deg, palette.dark.transparentize(45%), white.transparentize(100%)),
            ),
          )
        } else { () },
        block(
          width: 100%,
          height: if title != none { 1fr } else { 100% },
          inset: (x: 1.8cm, y: 0.9cm),
          align(left + horizon, stack(
            dir: ttb,
            spacing: 0.65cm,
            ..sections.map(sec => {
              let sec-slides = slides.filter(sl => sl.value.sec-idx == sec.value.idx)
              let target = if sec-slides.len() > 0 { sec-slides.first().location() } else { sec.location() }
              link(target, grid(
                columns: (auto, 1fr),
                column-gutter: 0.45cm,
                align: (center + horizon, left + horizon),
                circle(
                  radius: 8.5pt,
                  fill: palette.primary,
                  inset: 0pt,
                  align(center + horizon, text(fill: white, size: 11pt, weight: "bold", str(sec.value.idx))),
                ),
                text(size: calc.max(16pt, cfg.font-size * 1.05), weight: "medium", fill: palette.primary, sec.value.name),
              ))
            })
          ))
        )
      )
    )
  }
}

// 正文内容页
#let slide(title: none, subtitle: none, body) = {
  pagebreak(weak: true)
  [#metadata("content") <mengmm-page-kind>]
  context {
    let cfg = _cfg.get()
    let palette = cfg.palette
    let sec = _cur-sec.get()
    let subsec = _cur-subsec.get()
    let subsubsec = _cur-subsubsec.get()

    [#metadata((
      sec-idx: if sec != none { sec.idx } else { 0 },
      sec-name: if sec != none { sec.name } else { "" },
      subsec: subsec,
      subsubsec: subsubsec,
      has-title: title != none,
    )) <mengmm-slide>]

    let effective-header-logo = if cfg.header-logo != none { cfg.header-logo } else { cfg.logo }
    let show-header-logo = cfg.content-logo-pos == "header-right" and effective-header-logo != none

    block(
      width: 100%,
      height: 100%,
      spacing: 0pt,
      stack(
        dir: ttb,
        spacing: 0pt,
        ..if title != none {
          (
            block(
              width: 100%,
              fill: palette.primary,
              inset: (x: 0.75cm, y: 0.28cm),
              grid(
                columns: if show-header-logo { (1fr, auto) } else { (1fr,) },
                align: (left + horizon, right + horizon),
                stack(
                  dir: ttb,
                  spacing: 0.12cm,
                  text(size: calc.max(17pt, cfg.font-size * 1.15), weight: "semibold", fill: white, title),
                  ..if subtitle != none {
                    (text(size: 11pt, fill: white.transparentize(15%), subtitle),)
                  } else { () },
                ),
                ..if show-header-logo {
                  (_render-logo(effective-header-logo, height: cfg.content-logo-height),)
                } else { () },
              ),
            ),
            rect(
              width: 100%,
              height: 2.2pt,
              fill: gradient.linear(angle: 90deg, palette.dark.transparentize(45%), white.transparentize(100%)),
            ),
          )
        } else { () },
        block(
          width: 100%,
          height: 1fr,
          inset: (x: 1.05cm, top: 0.55cm, bottom: 0.45cm),
          align(left + horizon, body),
        ),
      )
    )
  }
}

// 尾页
#let thanks-slide(message: "Thanks!") = {
  pagebreak(weak: true)
  [#metadata("thanks") <mengmm-page-kind>]
  context {
    let cfg = _cfg.get()
    let palette = cfg.palette
    block(
      width: 100%,
      height: 100%,
      align(center + horizon, text(
        font: ("Snell Roundhand", "Apple Chancery", "Zapfino", "Georgia", "Libertinus Serif"),
        size: 40pt,
        style: "italic",
        fill: palette.text,
        message,
      ))
    )
  }
}

// ============================================================
// 5. 内容排版组件（block / exampleblock / 多栏）
// ============================================================
#let block-box(title: none, body) = context {
  let cfg = _cfg.get()
  let palette = cfg.palette
  let hdr-size = calc.max(12.5pt, cfg.font-size * 1.0)
  block(
    width: 100%,
    spacing: 0.7em,
    radius: 2pt,
    clip: true,
    stroke: 0.6pt + palette.border,
    stack(
      dir: ttb,
      spacing: 0pt,
      ..if title != none {
        (block(
          width: 100%,
          fill: palette.primary,
          inset: (x: 0.7em, y: 0.42em),
          text(size: hdr-size, weight: "semibold", fill: white, title),
        ),)
      } else { () },
      block(
        width: 100%,
        fill: palette.tint,
        inset: (x: 0.75em, y: 0.55em),
        body,
      ),
    ),
  )
}

#let example-block(title: none, body) = context {
  let cfg = _cfg.get()
  let palette = cfg.palette
  let hdr-size = calc.max(14pt, cfg.font-size * 1.06)
  block(
    width: 100%,
    spacing: 0.75em,
    stack(
      dir: ttb,
      spacing: 0.35em,
      ..if title != none {
        (text(size: hdr-size, weight: "semibold", fill: palette.primary, title),)
      } else { () },
      block(width: 100%, inset: (left: 0.2em), body),
    ),
  )
}

#let cols(widths: auto, gutter: 1.2em, ..bodies) = {
  let items = bodies.pos()
  let col-spec = if widths == auto { (1fr,) * items.len() } else { widths }
  grid(
    columns: col-spec,
    column-gutter: gutter,
    align: top + left,
    ..items,
  )
}
