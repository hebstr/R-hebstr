#' Save a ggplot, table, grid graphic, widget, or workbook to disk
#'
#' Export a ggplot, gt, gtsummary, or grid grob object to PNG (and SVG or
#' HTML depending on the object type), a flextable to DOCX, an htmlwidget to
#' HTML, an `openxlsx2` workbook to XLSX, or a Mermaid diagram from
#' [easy_diagram()] to SVG and PNG. A figure also goes to an editable
#' PPTX slide under `pptx = TRUE`, a widget to PNG under `png = TRUE`, and the
#' variable dictionary [get_vars_dict()] returns also goes to XLSX and JSON. A
#' named list of such objects is written element by element into a folder of
#' its own. Opens the result in a browser unless `quiet = TRUE`.
#'
#' @param x A ggplot, ggmatrix, gt_tbl, gtsummary, flextable (what
#'   [tbl_format()] returns under `options(hebstr.docx = TRUE)`), grid grob
#'   (for example a Gmisc flowchart built from `boxGrob()`/`connectGrob()`),
#'   htmlwidget (a [reactable::reactable()], say), `hebstr_dict` (what
#'   [get_vars_dict()] returns), or wbWorkbook object, such as the one
#'   [get_xlsx()] returns, `hebstr_diagram` (what [easy_diagram()]
#'   returns), or ggsql plot (what [ggsql::ggsql_execute()] returns), written
#'   like a ggplot as an SVG and a PNG.
#'
#'   The path to a `.ggsql` file is run through `reader`, and the plot it
#'   draws is written as a ggsql plot, named after the file unless `filename`
#'   is given.
#'
#'   A bare named list of such objects is written element by element, each
#'   file taking `sep` and the element name after `filename`, all of them
#'   sharing the folder the list derives. The names are folded into kebab-case
#'   along with the rest of the filename, so they have to stay distinct once
#'   folded. Only a list of class `"list"` is taken this way: an object
#'   carrying a class of its own is one output, list though it may be, which
#'   is what sends a `hebstr_dict` down its own branch rather than into the
#'   walk.
#' @param filename Output filename (without extension). Defaults to the name
#'   of the object passed as `x`, and is required when `x` is anything else
#'   than a name: the deparsed call would name the folder and the file after
#'   the whole expression. Written out in kebab-case: lowercased, with every
#'   run of non-alphanumeric characters folded into a single dash, so
#'   `tbl_demo` writes `tbl-demo.html`.
#' @param dir Output directory. Created if it does not exist. Defaults
#'   to `getOption("easy_out.dir", "output")`.
#' @param subdir Folder created inside `dir` to hold this output. `TRUE` (the
#'   default) derives it from `filename` by that same rule, so `fig_surv_strata`
#'   writes `fig-surv-strata/fig-surv-strata.svg`. The derivation happens
#'   before `suffix` is appended, so the variants of one output share a
#'   folder. For a list it happens once, from the base name rather than from
#'   the name each element carries, so the elements stay grouped:
#'   `fig-surv-strata/fig-surv-strata-os.svg`. `FALSE` writes straight into
#'   `dir`. A string names the folder itself, taken as given.
#' @param suffix Optional suffix appended to `filename`.
#' @param sep Separator between `filename` and `suffix`, and between
#'   `filename` and the element name for a list. Folded into a dash along
#'   with the rest of the name, so it separates without surviving verbatim.
#' @param width Width of the output. For gt tables: table width in pixels,
#'   overriding the width the object carries from [tbl_format()]. When left
#'   `NULL`, a table declaring its own width keeps it, and one declaring none
#'   gets 700. For plots, ggsql plots and grid graphics: SVG width in inches
#'   (default 7). For a grid grob under `crop = TRUE`, `width` and `height`
#'   are a canvas budget rather than the size of the exported file, which
#'   is trimmed back to the drawing it contains. For a widget under
#'   `png = TRUE`: the viewport width in pixels the capture composes at
#'   (default 950), the HTML itself carrying its own layout. Ignored for a
#'   flextable, whose width is a fraction of the page that only
#'   [tbl_format()] can compute, and for a diagram, which keeps the natural
#'   size its layout gives it.
#' @param height Height in inches for SVG output of plots, ggsql plots and
#'   grid graphics only. `NULL` (default) uses the nombre d'or: `width / 1.618`. Ignored
#'   for tables, widgets, workbooks and diagrams.
#' @param px Height in pixels for the PNG of plots, ggsql plots and grid
#'   graphics. For a
#'   grid grob under `crop = TRUE` it sizes the canvas the drawing is measured
#'   on rather than the file written, which comes back shorter by whatever the
#'   trim removes, as `width` and `height` do. Ignored for a diagram, whose PNG
#'   is its natural size at twice the pixel density.
#' @param crop If `TRUE` (the default, read from
#'   `getOption("easy_out.crop")`), trim the canvas of a grid grob, in the
#'   SVG and in the PNG alike, to the bounding box of the drawing, keeping a
#'   small margin. The box is measured on the PNG, so both files are trimmed
#'   by the same fractions of the canvas. Grob positions
#'   are relative to the whole page, so a drawing covering a sub-rectangle
#'   leaves an empty band that no `width`/`height` value removes. Ignored
#'   for tables, plots and ggsql plots, whose margins come from the theme,
#'   and for widgets,
#'   workbooks and diagrams, whose layout already ends on the drawing. Ignored
#'   for the PPTX slide too, which carries the whole
#'   canvas: an editable object is cropped in the tool that opens it.
#' @param pptx If `TRUE`, also write the plot or grid graphic to a PPTX slide,
#'   as an editable DrawingML shape rather than an image. Defaults to
#'   `getOption("easy_out.pptx", FALSE)`, and requires the \pkg{rvg} package.
#'   The slide is the default 4:3 `Office Theme` one, and the drawing is
#'   scaled to fit it and centred. Fonts are named in the slide rather than
#'   embedded, so a reader without the family installed gets a substitute.
#'   Tables, widgets, workbooks, diagrams and ggsql plots have no slide form
#'   and error out.
#' @param png If `TRUE`, also capture a widget, or the dictionary
#'   [get_vars_dict()] returns, to PNG from the standalone
#'   HTML this branch has just written. Defaults to
#'   `getOption("easy_out.png", FALSE)`, and needs a Chrome installation,
#'   which \pkg{chromote} locates on its own.
#'
#'   Off by default because the package cannot tell whether the image lies: a
#'   frame of an interactive widget freezes the search box and the filter row
#'   and stops at the first page, so a hundred rows look complete. Ask for it
#'   on a widget carrying its whole content, `pagination = FALSE` and no
#'   filters. The other classes either write their PNG already or have no
#'   image form, and ignore it.
#' @param pair If `TRUE`, write a figure (a plot, a ggsql plot, a grid graphic
#'   or a diagram)
#'   as a light and a dark pair, `<name>-light.{svg,png}` and
#'   `<name>-dark.{svg,png}`, and no bare `<name>.svg` or `<name>.png`.
#'   Defaults to `getOption("easy_out.pair", FALSE)`, which [out_qmd()] reads
#'   too, so the writer and the reader agree on which files exist. The other
#'   classes ignore it: a table follows the page's scheme through its own
#'   stylesheet.
#'
#'   The dark SVG of a plot, a ggsql plot or a grid graphic is the light one
#'   with its neutral
#'   colours mirrored between the dark page's text and surface colours, and the
#'   dark SVG of a diagram sets the
#'   `--pele-*` custom properties its drawing reads. The dark PNG is captured
#'   by Chrome from the dark SVG, at the resolution of the light PNG, which
#'   makes a Chrome installation a need of `easy_out()` for figures too.
#' @param quiet If `TRUE`, suppress auto-opening the output in a browser. Defaults
#'   to `getOption("easy_out.quiet", FALSE)`.
#' @param export If `FALSE`, return without writing anything. The arguments
#'   are checked first, so a call the Word render skips still fails on an
#'   unsupported class, on a slide asked of a table, or on a name nothing can
#'   be built from: one source feeds both renders, and a call has to fail the
#'   same way under each. Defaults to
#'   `getOption("easy_out.export")`, itself defaulting to `FALSE` under
#'   `options(hebstr.docx = TRUE)`: under a Word render the table goes into
#'   the document rather than into a file of its own. The guard is read from
#'   the session option alone, never from the class of `x`, so writing
#'   anything at all during a Word run takes an explicit `export = TRUE`.
#'   That is the way to get a standalone `.docx` out of a script: set both
#'   options for the run, and the flextable [tbl_format()] returns is written
#'   beside the outputs of the other scripts.
#' @param web_fonts Faces embedded into the SVG, as [svglite::font_face()]
#'   blocks. Defaults to the bundled faces for the font `set_opts()` resolved,
#'   and to `NULL` for a family the package does not ship, which leaves the SVG
#'   rendering in whatever the reader has installed. Supply your own to cover
#'   another family; build them with `woff2` given as a `data:` URI rather than
#'   `embed = TRUE`, which re-emits the face as uncompressed TTF. A diagram
#'   and a ggsql plot ignore it: their SVG carries the face the package
#'   bundles for the resolved family, when it ships one, whatever this says.
#' @param reader The ggsql reader a `.ggsql` file passed as `x` is run
#'   through, such as one [ggsql::custom_reader()] builds over a DBI
#'   connection. Defaults to `getOption("easy_out.reader")`, so a script
#'   writing several files sets it once. Ignored for any other `x`.
#'
#' @details
#' A diagram is rendered with Pele through Node.js 20 or later, so `easy_out()`
#' aborts before writing anything when Node is not on the `PATH`. The SVG
#' carries its own font face and a palette taken from [set_opts()], the PNG is
#' drawn by Chrome (as for a table) from that same SVG, and neither the slide
#' of `pptx` nor `crop` applies to it.
#'
#' A ggsql plot needs the \pkg{ggsql} package, claimed once the export is
#' decided, so a Word render that writes nothing does not ask for it. Its SVG
#' is drawn by ggsql at 96 dpi, so `width` and `height` keep their meaning in
#' inches, and takes the session font and the face the package bundles for it
#' in place of the `sans-serif` ggsql writes. Its PNG is drawn by Chrome from
#' that SVG, `px` pixels high, and neither `crop` nor the slide of `pptx`
#' applies to it.
#'
#' A `.ggsql` file is read and checked by [ggsql::ggsql_validate()] whether or
#' not the export is decided, so a Word render refuses a missing file, a
#' missing reader, an invalid query or one without a `VISUALISE` clause as a
#' plain run does. Only the run that writes executes it, through
#' [ggsql::ggsql_execute()], and a query the database refuses aborts before
#' any folder is created.
#'
#' In a remote session, the exported file lives on the server while the
#' browser runs on the local machine, so a file path cannot be opened.
#' `easy_out()` then serves `dir` over HTTP on the loopback interface and
#' opens `http://localhost:<port>/<file>`, which the IDE forwards.
#' The choice is read from `getOption("easy_out.serve")`: `NULL` (the
#' default) detects a remote session through `SSH_CONNECTION`, while `TRUE`
#' or `FALSE` forces the HTTP or the file-path route. Its port comes from
#' `getOption("easy_out.port")`, a free one when unset. The server is started
#' once per session, and restarted whenever `dir` or the requested port
#' changes. Should it fail to start, the file path is opened instead.
#' `subdir` never restarts it: the root served stays `dir`, and the folder
#' comes through as a path segment of the URL.
#'
#' @return `NULL` (invisibly). Called for its side effects.
#' @export
#'
#' @examples
#' \dontrun{
#' easy_out(my_plot)
#' easy_out(my_table, suffix = "v2", quiet = TRUE)
#' easy_out(get_xlsx(list(iris = iris)), filename = "tables")
#' easy_out(list(os = p1, pfs = p2), filename = "fig_surv")
#' easy_out("plots/visits.ggsql", reader = ggsql::duckdb_reader("study.duckdb"))
#'
#' # a Word file of every table of scripts/, beside the HTML and PNG of a
#' # plain run: hebstr.docx picks the flextable branch, easy_out.export says
#' # the table is wanted as a file rather than inside a rendered document
#' withr::with_options(
#'   list(hebstr.docx = TRUE, easy_out.export = TRUE),
#'   auto_exec()
#' )
#' }
#'
easy_out <- \(
  x,
  filename = NULL,
  dir = getOption("easy_out.dir", default = "output"),
  subdir = TRUE,
  suffix = "",
  sep = "_",
  width = NULL,
  height = NULL,
  px = 1200,
  crop = getOption("easy_out.crop", default = TRUE),
  pptx = getOption("easy_out.pptx", default = FALSE),
  png = getOption("easy_out.png", default = FALSE),
  pair = getOption("easy_out.pair", default = FALSE),
  quiet = getOption("easy_out.quiet", default = FALSE),
  export = getOption("easy_out.export", default = !.is_docx()),
  web_fonts = .web_fonts(),
  reader = getOption("easy_out.reader")
) {
  if (!is_bool(quiet)) {
    cli_abort("{.arg quiet} must be {.code TRUE} or {.code FALSE}.")
  }

  if (!is_bool(export)) {
    cli_abort("{.arg export} must be {.code TRUE} or {.code FALSE}.")
  }

  if (!is_bool(crop)) {
    cli_abort("{.arg crop} must be {.code TRUE} or {.code FALSE}.")
  }

  if (!is_bool(pptx)) {
    cli_abort("{.arg pptx} must be {.code TRUE} or {.code FALSE}.")
  }

  if (!is_bool(png)) {
    cli_abort("{.arg png} must be {.code TRUE} or {.code FALSE}.")
  }

  if (!is_bool(pair)) {
    cli_abort("{.arg pair} must be {.code TRUE} or {.code FALSE}.")
  }

  .check_subdir(subdir)

  check_affix <- \(value, arg) {
    if (length(value) != 1L || is.na(value)) {
      cli_abort("{.arg {arg}} must be a single non-missing value.")
    }
  }

  check_affix(suffix, "suffix")
  check_affix(sep, "sep")

  x_expr <- enexpr(x)
  label <- as_label(x_expr)

  is_list <- is_bare_list(x)
  query <- NULL

  if (is_list) {
    leaves <- .out_leaves(x, sep)

    if (is.null(filename)) {
      filename <- .out_label(x_expr)
    }

    bases <- map_chr(paste0(filename, sep, names(leaves), recycle0 = TRUE), .out_name)

    if (anyDuplicated(bases)) {
      cli_abort(c(
        "{.arg x} holds element names that fold onto one filename.",
        "i" = "Folded to: {.val {unique(bases[duplicated(bases)])}}.",
        "i" = "Element names are written in kebab-case, so they have to stay distinct once folded."
      ))
    }

    for (i in seq_along(leaves)) {
      .out_check(leaves[[i]], pptx, names(leaves)[[i]])
    }

    for (leaf in leaves) {
      if (.is_ggsql_file(leaf)) {
        .ggsql_query(leaf, reader)
      }
    }
  } else {
    .out_check(x, pptx, label)

    if (.is_ggsql_file(x)) {
      query <- .ggsql_query(x, reader)
      label <- fs::path_file(x)
      filename <- filename %||% as.character(fs::path_ext_remove(fs::path_file(x)))
    }

    if (is.null(filename)) {
      filename <- .out_label(x_expr)
    }

    .out_name(filename)
  }

  if (!export) {
    return(invisible(NULL))
  }

  clear_vars()

  if (pptx) {
    check_installed("rvg", reason = "to write a PPTX slide.")
  }

  if (!is.null(query)) {
    x <- .ggsql_run(reader, query, x)
  }

  has_diagram <-
    if (is_list) {
      any(map_lgl(leaves, inherits, "hebstr_diagram"))
    } else {
      inherits(x, "hebstr_diagram")
    }

  diagram <- NULL

  if (has_diagram) {
    if (is_list) {
      .diagram_node()
    } else {
      diagram <- .diagram_svg(x$text)
    }
  }

  has_ggsql <-
    if (is_list) {
      any(map_lgl(leaves, .is_ggsql))
    } else {
      .is_ggsql(x)
    }

  ggsql_svg <- NULL

  if (has_ggsql) {
    check_installed("ggsql", reason = "to write a ggsql plot.")

    if (!is_list) {
      ggsql_svg <- .ggsql_svg(x, width, height)
    }
  }

  if (is_list) {
    subdir <- .out_subdir(filename, subdir)

    frame <- env(current_env(), !!!x)

    for (nm in names(x)) {
      eval_bare(
        expr(easy_out(
          x = !!sym(nm),
          filename = !!paste0(filename, sep, nm),
          dir = !!dir,
          subdir = !!subdir,
          suffix = !!suffix,
          sep = !!sep,
          width = !!width,
          height = !!height,
          px = !!px,
          crop = !!crop,
          pptx = !!pptx,
          png = !!png,
          pair = !!pair,
          quiet = !!quiet,
          export = !!export,
          web_fonts = !!web_fonts,
          reader = !!reader
        )),
        env = frame
      )
    }

    return(invisible(NULL))
  }

  cli_h1("easy_out")
  cat_line()

  cli_alert_info("Object: {.strong {label}} {.cls {class(x)}}")
  cat_line()

  name <- .out_subdir(filename, subdir)
  out_dir <- if (isFALSE(name)) fs::path(dir) else fs::path(dir, name)

  fs::dir_create(out_dir)

  if (nzchar(suffix)) {
    filename <- paste0(filename, sep, suffix)
  }

  path <- fs::path(out_dir, .out_name(filename))
  to_png <- fs::path(path, ext = "png")

  light <- if (pair) str_c(path, "-light") else path
  dark <- str_c(path, "-dark")

  cli_output <- \(files, browse) {
    files_list <- map_chr(
      files,
      ~ format_inline("{cli::col_br_red(fs::path_file(.))}")
    )

    cat_line()
    cli_alert_info("Files saved in {.strong {.path {fs::path_abs(out_dir)}}}")
    cat_line()
    cli_ul(files_list)
    cat_line()

    cli_rule()

    if (!quiet) {
      browseURL(browse_url(browse, dir))

      test <- format_inline(
        "{.arg quiet = TRUE} or {.code options(easy_out.quiet = TRUE)}"
      )

      cli_inform(
        message = c(
          "i" = cli::col_grey('Set {test} to disable auto-opening in browser.')
        ),
        .frequency = "once",
        .frequency_id = "easy_out_quiet_hint"
      )
    }
  }

  ### TAB -------------------------------------------------------------------------

  if (inherits(x, c("gt_tbl", "gtsummary"))) {
    to_html <- fs::path(path, ext = "html")

    if (inherits(x, "gtsummary")) {
      x <- as_gt(x)
    }

    given <- !is.null(width)

    gt_width <-
      x[["_options"]] |>
      filter(parameter == "table_width") |>
      pull(value) |>
      unlist()

    declared <- length(gt_width) == 1L && !identical(gt_width, "auto")
    gt_px <- as.numeric(str_extract(gt_width, "^([0-9.]+)px$", group = 1))

    if (!given) {
      width <- if (length(gt_px) == 1L && !is.na(gt_px)) gt_px else 700
    }

    if (given || !declared) {
      x <- x |> tab_options(table.width = px(width))
    }

    faces <- .css_faces(.gt_family(x))

    if (!is.null(faces)) {
      x <- opt_css(x, css = faces)
    }

    cli_progress_step("Creating HTML file")

    gtsave(x, filename = to_html)

    cli_progress_step("Creating PNG file")

    webshot(
      url = to_html,
      file = to_png,
      vwidth = width * 1.1,
      vheight = 1,
      zoom = 3,
      quiet = TRUE
    )

    cli_progress_done()

    cli_output(
      files = c(to_html, to_png),
      browse = to_html
    )

    ### DOCX -------------------------------------------------------------------------
  } else if (inherits(x, "flextable")) {
    to_docx <- fs::path(path, ext = "docx")

    cli_progress_step("Creating DOCX file")

    .out_docx(x, to_docx)

    cli_progress_done()

    cli_output(
      files = to_docx,
      browse = to_docx
    )

    ### PLOT -------------------------------------------------------------------------
  } else if (is_ggplot(x) || inherits(x, "ggmatrix")) {
    to_svg <- fs::path(light, ext = "svg")
    to_png <- fs::path(light, ext = "png")

    if (is.null(width)) {
      width <- 7
    }
    if (is.null(height)) {
      height <- width / 1.618
    }

    cli_progress_step("Creating SVG file")

    ggsave(
      filename = to_svg,
      plot = x,
      device = svglite::svglite,
      width = width,
      height = height,
      system_fonts = .device_fonts(),
      web_fonts = web_fonts
    )

    .svg_preserve(to_svg)

    cli_progress_step("Creating PNG file")

    ggsave(
      filename = to_png,
      plot = x,
      device = ragg::agg_png,
      width = width,
      height = height,
      dpi = px / height
    )

    to_dark <- .out_dark(pair, to_svg, to_png, dark)

    to_pptx <- .out_pptx(pptx, light, \() print(x), width, height)

    cli_progress_done()

    cli_output(
      files = c(to_svg, to_png, to_dark, to_pptx),
      browse = to_svg
    )

    ### GROB -------------------------------------------------------------------------
  } else if (grid::is.grob(x)) {
    to_svg <- fs::path(light, ext = "svg")
    to_png <- fs::path(light, ext = "png")

    if (is.null(width)) {
      width <- 7
    }
    if (is.null(height)) {
      height <- width / 1.618
    }

    cli_progress_step("Creating SVG file")

    svglite::svglite(
      to_svg,
      width = width,
      height = height,
      system_fonts = .device_fonts(),
      web_fonts = web_fonts
    )

    local({
      on.exit(suppressWarnings(grDevices::dev.off()), add = TRUE)
      grid::grid.newpage()
      grid::grid.draw(x)
    })

    .svg_preserve(to_svg)

    cli_progress_step("Creating PNG file")

    .draw_png(x, to_png, width, height, px / height)

    box <- if (crop) .ink_box(to_png) else NULL

    if (!is.null(box)) {
      svg_crop(to_svg, box = box)
      .png_crop(to_png, .crop_box(box, .crop_margin, width, height))
    }

    draw <- \() {
      grid::grid.newpage()
      grid::grid.draw(x)
    }

    to_dark <- .out_dark(pair, to_svg, to_png, dark)

    to_pptx <- .out_pptx(pptx, light, draw, width, height)

    cli_progress_done()

    cli_output(
      files = c(to_svg, to_png, to_dark, to_pptx),
      browse = to_svg
    )

    ### DIAGRAM -------------------------------------------------------------------------
  } else if (inherits(x, "hebstr_diagram")) {
    to_svg <- fs::path(light, ext = "svg")
    to_png <- fs::path(light, ext = "png")

    cli_progress_step("Creating SVG file")

    writeLines(diagram$svg, to_svg, useBytes = TRUE)

    .svg_preserve(to_svg)

    cli_progress_step("Creating PNG file")

    shot <- .diagram_png(to_svg, to_png, diagram$width, diagram$height)

    to_dark <- NULL

    if (pair) {
      cli_progress_step("Creating dark SVG and PNG files")

      dark_svg <- fs::path(dark, ext = "svg")

      writeLines(.diagram_dark(diagram$svg), dark_svg, useBytes = TRUE)

      .svg_preserve(dark_svg)

      to_dark <- c(
        dark_svg,
        .diagram_png(dark_svg, fs::path(dark, ext = "png"), diagram$width, diagram$height)
      )
    }

    cli_progress_done()

    cli_output(
      files = c(to_svg, shot, to_dark),
      browse = to_svg
    )

    ### GGSQL -------------------------------------------------------------------------
  } else if (.is_ggsql(x)) {
    to_svg <- fs::path(light, ext = "svg")
    to_png <- fs::path(light, ext = "png")

    cli_progress_step("Creating SVG file")

    writeLines(ggsql_svg, to_svg, useBytes = TRUE)

    .svg_preserve(to_svg)

    cli_progress_step("Creating PNG file")

    size <- .svg_size(to_svg)

    shot <- .diagram_png(
      to_svg,
      to_png,
      ceiling(size[["width"]]),
      ceiling(size[["height"]]),
      px / size[["height"]]
    )

    to_dark <- if (is.null(shot)) NULL else .out_dark(pair, to_svg, to_png, dark)

    cli_progress_done()

    cli_output(
      files = c(to_svg, shot, to_dark),
      browse = to_svg
    )

    ### XLSX -------------------------------------------------------------------------
  } else if (inherits(x, "wbWorkbook")) {
    to_xlsx <- fs::path(path, ext = "xlsx")

    cli_progress_step("Creating XLSX file")

    wb_save(x, file = to_xlsx)

    cli_progress_done()

    cli_output(
      files = to_xlsx,
      browse = to_xlsx
    )

    ### WIDGET -------------------------------------------------------------------------
  } else if (inherits(x, c("hebstr_dict", "htmlwidget"))) {
    is_dict <- inherits(x, "hebstr_dict")
    widget <- if (is_dict) x$output else x

    to_html <- fs::path(path, ext = "html")

    cli_progress_step("Creating HTML file")

    local({
      withr::local_dir(out_dir)
      saveWidget(
        widget,
        file = fs::path_file(to_html),
        selfcontained = .self_contained()
      )
    })

    to_shot <- .out_shot(png, to_html, to_png, width)

    to_xlsx <- NULL
    to_json <- NULL

    if (is_dict) {
      cli_progress_step("Creating XLSX file")

      to_xlsx <- fs::path(path, ext = "xlsx")
      sheets <- set_names(list(x$data), .out_sheet(fs::path_file(path)))

      wb_save(get_xlsx(sheets, halign = .dict_halign()), file = to_xlsx)

      cli_progress_step("Creating JSON file")

      to_json <- fs::path(path, ext = "json")

      write_json(
        x$json,
        path = to_json,
        pretty = TRUE,
        auto_unbox = TRUE,
        digits = 3,
        na = "null"
      )
    }

    cli_progress_done()

    cli_output(
      files = c(to_html, to_shot, to_xlsx, to_json),
      browse = to_html
    )
  }

  invisible(NULL)
}

.out_leaves <- \(x, sep, path = NULL) {
  if (!is_bare_list(x)) {
    return(set_names(list(x), path))
  }

  if (!is_named(x)) {
    cli_abort("{.arg x} must be a named list, as must any list inside it.")
  }

  leaves <- list()

  for (nm in names(x)) {
    leaves <- c(leaves, .out_leaves(x[[nm]], sep, paste(c(path, nm), collapse = sep)))
  }

  leaves
}

.out_check <- \(x, pptx, label) {
  is_supported <-
    is_ggplot(x) ||
    inherits(
      x,
      c(
        "ggmatrix",
        "gt_tbl",
        "gtsummary",
        "flextable",
        "wbWorkbook",
        "hebstr_dict",
        "hebstr_diagram",
        "htmlwidget"
      )
    ) ||
    grid::is.grob(x) ||
    .is_ggsql(x) ||
    .is_ggsql_file(x)

  if (!is_supported) {
    cli_abort(c(
      "{.strong {label}} must be a gt/gtsummary/flextable, ggplot, ggsql, grid grob, diagram, widget, or workbook object, the path to a {.file .ggsql} file, or a named list of them",
      "i" = "Received object of class: {.cls {class(x)}}"
    ))
  }

  is_figure <- is_ggplot(x) || inherits(x, "ggmatrix") || grid::is.grob(x)

  if (pptx && !is_figure) {
    cli_abort(c(
      "{.arg pptx} only covers a plot or a grid grob.",
      "i" = "Received object of class: {.cls {class(x)}}",
      "i" = "Pass {.code pptx = FALSE} to export {.strong {label}} without a slide."
    ))
  }

  invisible(NULL)
}

.check_subdir <- \(subdir) {
  valid <-
    is_bool(subdir) ||
    (is_scalar_character(subdir) && !is.na(subdir) && nzchar(subdir))

  if (!valid) {
    cli_abort(
      "{.arg subdir} must be {.code TRUE}, {.code FALSE}, or a folder name."
    )
  }

  invisible(NULL)
}

.out_subdir <- \(filename, subdir) {
  .check_subdir(subdir)

  if (isFALSE(subdir)) {
    return(FALSE)
  }

  if (is_scalar_character(subdir)) {
    return(subdir)
  }

  .out_name(filename)
}

.out_label <- \(expr) {
  label <- as_label(expr)

  if (!is_symbol(expr)) {
    folded <- .kebab(label)

    cli_abort(c(
      "{.arg filename} is required when {.arg x} is not a named object.",
      "i" = "{.arg x} was given as {.code {label}}, which would name a folder and a file {.val {folded}}.",
      "i" = "Assign the object first, or pass {.arg filename} to name the output."
    ))
  }

  label
}

.out_name <- \(filename) {
  if (!is_scalar_character(filename) || is.na(filename)) {
    cli_abort("{.arg filename} must be a single string.")
  }

  name <- .kebab(filename)

  if (!nzchar(name)) {
    cli_abort(c(
      "{.arg filename} holds nothing a name can be built from: {.val {filename}}.",
      "i" = "A folder and a file are both named after it, so it needs at least one alphanumeric character."
    ))
  }

  name
}

.kebab <- \(x) {
  x |>
    str_replace_all("[^[:alnum:]]+", "-") |>
    str_remove_all("^-+|-+$") |>
    str_to_lower()
}

.self_contained <- \() {
  if (is_installed("rmarkdown") && rmarkdown::pandoc_available()) {
    return(TRUE)
  }

  cli_warn(
    c(
      "Writing the widget beside its library folder: {.pkg pandoc} was not found.",
      "i" = "A self-contained file needs {.pkg pandoc}, which {.fun htmlwidgets::saveWidget} reaches through {.pkg rmarkdown}.",
      "i" = "The file stays readable in place, but moving it means moving the folder beside it."
    ),
    .frequency = "once",
    .frequency_id = "easy_out_self_contained"
  )

  FALSE
}

.out_sheet <- \(name) str_sub(name, 1, 31)

.out_shot <- \(png, to_html, to_png, width) {
  if (!png) {
    return(NULL)
  }

  cli_progress_step("Creating PNG file")

  if (is.null(width)) {
    width <- 950
  }

  failed <- tryCatch(
    {
      session <- ChromoteSession$new(width = width, height = 800)
      on.exit(session$close(), add = TRUE)

      session$go_to(paste0(
        "file://",
        URLencode(as.character(fs::path_abs(to_html)))
      ))

      session$Runtime$evaluate(
        "document.documentElement.style.overflowY = 'hidden'"
      )

      session$screenshot(
        to_png,
        selector = ".html-widget",
        scale = 2,
        expand = 5,
        delay = 2
      )

      NULL
    },
    error = \(cnd) cnd
  )

  if (!is.null(failed) || !fs::file_exists(to_png)) {
    cli_warn(
      c(
        "No PNG was captured from {.path {fs::path_file(to_html)}}.",
        "i" = "The page has to reach Chrome: a sandboxed install (snap, flatpak) has a private {.path /tmp} and sees nothing written there.",
        "i" = "The HTML file itself was written and is unaffected."
      ),
      parent = failed
    )

    return(NULL)
  }

  to_png
}

.out_pptx <- \(pptx, path, draw, width, height) {
  if (!pptx) {
    return(NULL)
  }

  cli_progress_step("Creating PPTX file")

  to_pptx <- fs::path(path, ext = "pptx")

  doc <- add_slide(read_pptx(), layout = "Blank", master = "Office Theme")
  slide <- slide_size(doc)

  scale <- min(slide$width / width, slide$height / height)
  w <- width * scale
  h <- height * scale

  location <- ph_location(
    left = (slide$width - w) / 2,
    top = (slide$height - h) / 2,
    width = w,
    height = h
  )

  doc |>
    ph_with(
      value = rvg::dml(code = draw(), fonts = .device_fonts()),
      location = location
    ) |>
    print(target = to_pptx)

  to_pptx
}


.out_docx <- \(x, path) {
  families <- .ft_families(x)

  doc <- body_add_flextable(read_docx(), x)
  doc <- reduce(families, .docx_embed, .init = doc)

  print(doc, target = path)

  .docx_alt_name(path, families)

  path
}


.gt_family <- \(x) {
  family <-
    x[["_options"]] |>
    filter(parameter == "table_font_names") |>
    pull(value) |>
    unlist()

  if (length(family)) family[[1]] else NULL
}


.ft_families <- \(x) {
  parts <- c("header", "body", "footer")
  families <- map(parts, ~ as.vector(x[[.x]]$styles$text$font.family$data))

  sort(unique(unlist(families)), na.last = NA)
}


.docx_embed <- \(doc, family) {
  if (tolower(family) %in% tolower(.font_fallback)) {
    return(doc)
  }

  faces <- .font_faces(family)

  if (is.null(faces)) {
    return(doc)
  }

  exec(docx_embed_font, doc, font_family = family, !!!faces)
}


.docx_alt_name <- \(path, families) {
  dir <- withr::local_tempdir()
  zip::unzip(path, exdir = dir)

  table <- fs::path(dir, "word", "fontTable.xml")
  doc <- xml2::read_xml(table)

  ns <- c(w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
  root <- xml2::xml_find_first(doc, "/w:fonts", ns)

  declared <- xml2::xml_find_all(doc, "//w:font", ns)
  named <- xml2::xml_attr(declared, "w:name", ns)

  walk(families, \(family) {
    alt <- .font_fallback[!tolower(.font_fallback) %in% tolower(family)]

    if (!length(alt)) {
      return()
    }

    alt <- paste(alt, collapse = ", ")
    hit <- match(family, named)
    node <- if (is.na(hit)) NULL else declared[[hit]]

    if (is.null(node)) {
      node <- xml2::xml_add_child(root, "w:font", "w:name" = family)
      xml2::xml_add_child(node, "w:charset", "w:val" = "00")
      xml2::xml_add_child(node, "w:family", "w:val" = "swiss")
      xml2::xml_add_child(node, "w:pitch", "w:val" = "variable")
    }

    if (inherits(xml2::xml_find_first(node, "w:altName", ns), "xml_missing")) {
      xml2::xml_add_child(node, "w:altName", "w:val" = alt, .where = 0)
    }
  })

  xml2::write_xml(doc, table)

  rezip <- fs::file_temp(tmp_dir = fs::path_dir(path), ext = "docx")
  on.exit(unlink(rezip), add = TRUE)

  zip::zip(
    fs::path_abs(rezip),
    list.files(dir, recursive = TRUE, all.files = TRUE),
    root = dir
  )

  fs::file_move(rezip, path)

  path
}


#' Build a grid graphic against the device that will draw it
#'
#' Opens an off-screen device of the given size, evaluates `code` on it, then
#' closes it and restores the device that was current before. Pass the size
#' the graphic will be exported at, so that a layout computed while the grob
#' is built matches the canvas it ends up on.
#'
#' @param width,height Device size in inches. Pass the values [easy_out()]
#'   will be called with.
#' @param code Expression building the graphic. Evaluated once, on the device
#'   this function opens, so it has to be the construction itself rather than
#'   a graphic built beforehand. A bare symbol is rejected: its value was
#'   computed before the call, which leaves nothing for the device to measure.
#'
#' @return The value of `code`.
#' @export
#'
#' @details
#' `grid` resolves a unit against the device current at the moment of the
#' conversion, and a package that precomputes layout, `Gmisc` among them,
#' performs that conversion when the grob is created rather than when it is
#' drawn. A `Gmisc::boxGrob()` built in the IDE plot pane therefore carries
#' coordinates measured against the pane, and drawing it on the canvas
#' [easy_out()] opens displaces everything derived from a box edge:
#' `Gmisc::connectGrob(type = "N")` puts its horizontal segment halfway
#' between two boxes, and that half-distance shrinks as the construction
#' device gets shorter.
#'
#' The symptom is one script whose figure differs between the plot pane, a
#' 'Quarto' render and the exported file. Nothing errors, and the boxes
#' themselves look right, their text being measured in absolute units.
#'
#' Hoisting the construction into a variable reinstates that symptom, since
#' `code` is then a symbol whose value the enclosing assignment has already
#' forced. Splitting the construction out stays possible through a function,
#' called from `code`:
#'
#' ```
#' .flow_grob <- \() { ... }
#'
#' with_fig_device(width, height, code = .flow_grob())
#' ```
#'
#' @section Device family:
#' Text metrics differ from one device family to the next, so the construction
#' device has to come from the same family as the export. Measured on a
#' five-line box at 11 pt: `svglite` 156.43 pt wide, `cairo_pdf` 157.60 pt,
#' `ragg` 156.38 pt, and `pdf(NULL)` 150.08 pt, the last one reaching no
#' system font at all. [withr::with_svg()] wraps the cairo device and so does
#' not qualify here.
#'
#' `svglite::svgstring()` renders to a memory buffer rather than a file. It
#' measures identically to `svglite::svglite()` and writes nothing to disk.
#'
#' @section Cleanup:
#' The device is closed by its number, captured on opening. Closing whichever
#' device happens to be current on exit would close the wrong one as soon as
#' `code` leaves a device behind, which any error raised after a graphics call
#' does.
#'
#' @examples
#' \dontrun{
#' size <- list(width = 11.5, height = 8)
#'
#' flowchart <- with_fig_device(size$width, size$height, {
#'   screened <- Gmisc::boxGrob("Screened (n = 333)", x = 0.4, y = 0.7)
#'   included <- Gmisc::boxGrob("Included (n = 103)", x = 0.4, y = 0.3)
#'
#'   grid::grobTree(
#'     screened,
#'     included,
#'     Gmisc::connectGrob(screened, included, type = "N")
#'   )
#' })
#'
#' easy_out(flowchart, width = size$width, height = size$height)
#' }
#'
#' @seealso [easy_out()], which draws the graphic on a device of that size.
#'
with_fig_device <- \(width, height, code) {
  check_size <- \(value, arg) {
    valid <-
      (is_scalar_double(value) || is_scalar_integer(value)) &&
      !is.na(value) &&
      value > 0

    if (!valid) {
      cli_abort("{.arg {arg}} must be a single positive number, in inches.")
    }
  }

  check_size(width, "width")
  check_size(height, "height")

  code_expr <- if (missing(code)) NULL else enexpr(code)

  if (is_symbol(code_expr)) {
    name <- as.character(code_expr)

    cli_abort(c(
      "{.arg code} must be the expression building the graphic.",
      "x" = "{.var {name}} is already built when {.fn with_fig_device} is
             called, so the device it opens measures nothing.",
      "i" = "Inline the construction, or make {.var {name}} a function and
             call it: {.code code = {name}()}."
    ))
  }

  previous <- grDevices::dev.cur()

  svglite::svgstring(
    width = width,
    height = height,
    system_fonts = .device_fonts()
  )
  device <- grDevices::dev.cur()

  on.exit(
    {
      grDevices::dev.off(device)

      if (previous != 1L) {
        grDevices::dev.set(previous)
      }
    },
    add = TRUE
  )

  code
}

browse_url <- \(browse, dir) {
  if (!browse_remote()) {
    return(browse)
  }

  port <- browse_server(dir)

  if (is.null(port)) {
    return(browse)
  }

  rel <-
    fs::path_rel(fs::path_abs(browse), start = fs::path_abs(dir)) |>
    strsplit("/", fixed = TRUE) |>
    unlist() |>
    map_chr(URLencode, reserved = TRUE) |>
    paste(collapse = "/")

  sprintf("http://localhost:%s/%s", port, rel)
}

browse_remote <- \() {
  serve <- getOption("easy_out.serve", default = NULL)

  if (!is.null(serve) && !is_bool(serve)) {
    cli_abort(
      "{.code easy_out.serve} must be {.code TRUE}, {.code FALSE}, or {.code NULL}."
    )
  }

  if (is_bool(serve)) {
    return(serve)
  }

  nzchar(Sys.getenv("SSH_CONNECTION"))
}

browse_server <- \(dir) {
  dir <- fs::path_abs(dir)
  port <- getOption("easy_out.port", default = NULL)
  server <- .hebstr$.server
  alive <- !is.null(server) && server$handle$isRunning()

  kept <-
    alive &&
    identical(server$dir, dir) &&
    (is.null(port) || isTRUE(server$handle$getPort() == port))

  if (kept) {
    return(server$handle$getPort())
  }

  if (alive) {
    httpuv::stopServer(server$handle)
  }

  .hebstr$.server <- NULL

  handle <- tryCatch(
    suppressMessages(httpuv::runStaticServer(
      dir = dir,
      host = "127.0.0.1",
      port = port,
      background = TRUE,
      browse = FALSE
    )),
    error = \(cnd) {
      cli_inform(
        message = c(
          "!" = "Could not serve {.path {dir}} over HTTP, opening the file path instead.",
          "i" = conditionMessage(cnd),
          "i" = cli::col_grey(
            "A browser running outside this machine cannot reach a file path."
          )
        ),
        .frequency = "once",
        .frequency_id = "easy_out_serve_fallback"
      )

      NULL
    }
  )

  if (is.null(handle)) {
    return(NULL)
  }

  .hebstr$.server <- list(dir = dir, handle = handle)

  handle$getPort()
}

browse_stop <- \() {
  server <- .hebstr$.server

  if (!is.null(server) && server$handle$isRunning()) {
    httpuv::stopServer(server$handle)
  }

  .hebstr$.server <- NULL

  invisible(NULL)
}

.svg_preserve <- \(to_svg) {
  lines <- readLines(to_svg)

  if (!any(grepl("xml:space", lines, fixed = TRUE))) {
    lines <- sub("<svg ", '<svg xml:space="preserve" ', lines, fixed = TRUE)
    writeLines(lines, to_svg)
  }

  invisible(to_svg)
}

### GGSQL -----------------------------------------------------------------------

.ggsql_dpi <- 96

.is_ggsql <- \(x) {
  if (!inherits(x, "Spec") || !inherits(x, "R6") || !is.environment(x)) {
    return(FALSE)
  }

  enclos <- get0(".__enclos_env__", envir = x, inherits = FALSE)

  is.environment(enclos) && identical(environmentName(parent.env(enclos)), "ggsql")
}

.is_ggsql_file <- \(x) {
  is_scalar_character(x) && !is.na(x) && fs::path_ext(x) %in% "ggsql"
}

.ggsql_query <- \(path, reader) {
  if (!fs::file_exists(path)) {
    cli_abort("{.file {path}} does not exist.")
  }

  if (!inherits(reader, "Reader") || !inherits(reader, "R6")) {
    cli_abort(c(
      "{.arg reader} must be a ggsql reader to run {.file {path}}.",
      "i" = "Received object of class: {.cls {class(reader)}}",
      "i" = "Pass one built by ggsql, such as {.fn ggsql::custom_reader} or {.fn ggsql::duckdb_reader}, or set {.code options(easy_out.reader = )} once for the session."
    ))
  }

  check_installed("ggsql", reason = "to run a .ggsql file.")

  query <- str_c(readLines(path, warn = FALSE), collapse = "\n")
  check <- ggsql::ggsql_validate(query)

  if (!isTRUE(check$valid)) {
    errors <- check$errors$message

    cli_abort(c(
      "{.file {path}} is not a valid ggsql query.",
      set_names(str_c("{errors[[", seq_along(errors), "]]}"), rep("x", length(errors)))
    ))
  }

  if (!isTRUE(check$has_visual)) {
    cli_abort(c(
      "{.file {path}} has no {.code VISUALISE} clause, so it draws no plot.",
      "i" = "A table goes through {.fn ggsql::ggsql_execute_sql}, then {.fn tbl_format}."
    ))
  }

  query
}

.ggsql_run <- \(reader, query, path) {
  frame <- current_env()

  tryCatch(
    ggsql::ggsql_execute(reader, query),
    error = \(cnd) cli_abort("ggsql could not run {.file {path}}.", parent = cnd, call = frame)
  )
}

.ggsql_svg <- \(x, width = NULL, height = NULL, family = NULL) {
  width <- width %||% 7
  height <- height %||% (width / 1.618)
  family <- family %||% .text_font()

  svg <- ggsql::ggsql_render(
    ggsql::svg_writer(width * .ggsql_dpi, height * .ggsql_dpi, .ggsql_dpi),
    x
  )

  span <- str_locate(svg, "<svg[^>]*>")

  if (anyNA(span)) {
    cli_abort("ggsql returned no {.code <svg>} root to set the font on.")
  }

  font <- str_c('font-family="', .font_css(family), '"')
  root <- str_sub(svg, span[1, "start"], span[1, "end"])

  root <-
    if (str_detect(root, 'font-family="[^"]*"')) {
      str_replace(root, 'font-family="[^"]*"', \(match) font)
    } else {
      str_replace(root, "^<svg", \(match) str_c("<svg ", font))
    }

  faces <- .css_faces(family)
  style <- if (is.null(faces)) "" else str_c("<style>", faces, "</style>")

  str_c(
    str_sub(svg, 1, span[1, "start"] - 1),
    root,
    style,
    str_sub(svg, span[1, "end"] + 1)
  )
}

### DARK PAIR -------------------------------------------------------------------

.dark_surface <- "#101F29"

.dark_text <- "#E8E8E8"

.dark_threshold <- 0.12

.dark_pele <- c(
  bg = .dark_surface,
  fg = .dark_text,
  muted = "#a8b0b5",
  line = "#cfd6da",
  surface = "#18303d",
  `surface-alt` = "#1f3d4e",
  border = "#7d8f99"
)

.hex_rgb <- \(hex, arg) {
  if (!is_scalar_character(hex) || !str_detect(hex, "^#[0-9A-Fa-f]{6}$")) {
    cli_abort("{.arg {arg}} must be a single {.code #RRGGBB} colour.")
  }

  drop(grDevices::col2rgb(hex))
}

svg_dark <- \(
  to_svg,
  to_dark = to_svg,
  surface = .dark_surface,
  text = .dark_text,
  threshold = .dark_threshold
) {
  if (!is_scalar_double(threshold) || is.na(threshold) || threshold < 0 || threshold > 1) {
    cli_abort("{.arg threshold} must be a single number between 0 and 1.")
  }

  bg <- .hex_rgb(surface, "surface")
  fg <- .hex_rgb(text, "text")

  mirror <- \(hex) {
    rgb <- grDevices::col2rgb(hex)
    top <- apply(rgb, 2, max)
    low <- apply(rgb, 2, min)
    sat <- ifelse(top == 0, 0, (top - low) / top)
    lum <- colSums(rgb * c(0.299, 0.587, 0.114)) / 255
    mixed <- fg + outer(bg - fg, lum)

    ifelse(
      sat < threshold,
      grDevices::rgb(mixed[1, ], mixed[2, ], mixed[3, ], maxColorValue = 255),
      hex
    )
  }

  svg <- readLines(to_svg, warn = FALSE, encoding = "UTF-8")

  svg <- str_replace_all(svg, "(?<![\\w&])#[0-9A-Fa-f]{6}(?![\\w-])", mirror)

  writeLines(svg, to_dark, useBytes = TRUE)

  invisible(to_dark)
}

.diagram_dark <- \(svg, palette = .dark_pele) {
  vars <- str_c("--pele-", names(palette), ":", palette, ";", collapse = "")

  root_end <- str_locate(svg, ">")[1, "end"]
  root <- str_sub(svg, 1, root_end)

  if (!str_detect(root, fixed('style="'))) {
    cli_abort(
      "The diagram SVG has no {.code style} attribute on its root to set the dark palette on."
    )
  }

  str_c(
    str_replace(root, fixed('style="'), str_c('style="', vars)),
    str_sub(svg, root_end + 1)
  )
}

.svg_size <- \(to_svg) {
  root <- str_extract(
    str_flatten(readLines(to_svg, n = 5L, warn = FALSE), " "),
    "<svg[^>]*>"
  )

  extent <- \(attribute) {
    found <- str_match(
      root,
      str_c("\\s", attribute, "\\s*=\\s*['\"]([0-9.]+)([a-z]*)['\"]")
    )
    unit <- if (nzchar(found[1, 3])) found[1, 3] else "px"
    scale <- switch(unit, pt = 96 / 72, px = 1, `in` = 96, NA_real_)
    as.numeric(found[1, 2]) * scale
  }

  size <- c(width = extent("width"), height = extent("height"))

  if (anyNA(size)) {
    cli_abort("Could not read a size in pixels off the root of {.path {to_svg}}.")
  }

  size
}

.out_dark <- \(pair, to_svg, to_png, stem) {
  if (!pair) {
    return(NULL)
  }

  cli_progress_step("Creating dark SVG and PNG files")

  dark_svg <- fs::path(stem, ext = "svg")

  svg_dark(to_svg, dark_svg)

  size <- .svg_size(dark_svg)
  zoom <- image_info(image_read(to_png))$width / size[["width"]]

  c(
    dark_svg,
    .diagram_png(
      dark_svg,
      fs::path(stem, ext = "png"),
      ceiling(size[["width"]]),
      ceiling(size[["height"]]),
      zoom
    )
  )
}


.draw_png <- \(x, to_png, width, height, res) {
  family <- .text_font()

  ragg::agg_png(
    to_png,
    width = width,
    height = height,
    units = "in",
    res = res
  )

  local({
    on.exit(suppressWarnings(grDevices::dev.off()), add = TRUE)
    grid::grid.newpage()
    grid::pushViewport(grid::viewport(gp = grid::gpar(fontfamily = family)))
    grid::grid.draw(.grob_family(x, family))
  })

  invisible(to_png)
}


.grob_family <- \(x, family) {
  if (inherits(x, "gpar")) {
    if (!is.null(x$fontfamily)) {
      x$fontfamily[!nzchar(x$fontfamily)] <- family
    }

    return(x)
  }

  if (is_bare_list(x) || grid::is.grob(x) || inherits(x, "gList")) {
    for (i in seq_along(unclass(x))) {
      item <- x[[i]]

      if (!is.null(item)) {
        x[[i]] <- .grob_family(item, family)
      }
    }
  }

  x
}

.png_crop <- \(to_png, box) {
  image <- image_read(to_png)
  info <- image_info(image)

  x0 <- round(box[["x0"]] * info$width)
  y0 <- round(box[["y0"]] * info$height)
  w <- round(box[["x1"]] * info$width) - x0
  h <- round(box[["y1"]] * info$height) - y0

  if (w >= info$width && h >= info$height) {
    return(invisible(FALSE))
  }

  image |>
    image_crop(geometry_area(w, h, x0, y0)) |>
    image_write(
      to_png,
      format = "png",
      defines = c("png:exclude-chunks" = "time")
    )

  invisible(TRUE)
}

svg_ink_box <- \(to_svg, tol = 0.04) {
  raster <- fs::file_temp(ext = "png")
  on.exit(unlink(raster), add = TRUE)

  to_svg |>
    image_read_svg() |>
    image_write(raster, format = "png")

  .ink_box(raster, tol = tol, seam = TRUE)
}

.ink_box <- \(raster, tol = 0.04, seam = FALSE) {
  pixels <- readPNG(raster)

  if (length(dim(pixels)) == 2L) {
    pixels <- array(pixels, dim = c(dim(pixels), 1L))
  }

  channels <- dim(pixels)[3]
  has_alpha <- channels %in% c(2L, 4L)
  colors <- seq_len(channels - as.integer(has_alpha))

  quantized <- reduce(
    seq_len(channels),
    \(acc, i) acc * 256 + round(pixels[,, i] * 255),
    .init = 0
  )

  values <- unique(as.vector(quantized))
  modal <- values[which.max(tabulate(match(quantized, values)))]
  background <- which(quantized == modal)[1]

  visible <- if (has_alpha) {
    pixels[,, channels] > tol
  } else {
    array(TRUE, dim = dim(pixels)[1:2])
  }

  ink <- if (has_alpha && pixels[,, channels][background] <= tol) {
    visible
  } else {
    delta <- reduce(
      colors,
      \(acc, i) pmax(acc, abs(pixels[,, i] - pixels[,, i][background])),
      .init = 0
    )

    visible & delta > tol
  }

  height <- dim(ink)[1]
  width <- dim(ink)[2]

  if (height < 3 || width < 3) {
    return(NULL)
  }

  if (seam) {
    ink[c(1, height), ] <- FALSE
    ink[, c(1, width)] <- FALSE
  }

  rows <- which(apply(ink, 1, any))
  cols <- which(apply(ink, 2, any))

  if (length(rows) == 0 || length(cols) == 0) {
    return(NULL)
  }

  c(
    x0 = (min(cols) - 1) / width,
    x1 = max(cols) / width,
    y0 = (min(rows) - 1) / height,
    y1 = max(rows) / height
  )
}

.crop_margin <- 0.03

.crop_box <- \(box, margin, width, height) {
  w <- (box[["x1"]] - box[["x0"]]) * width
  h <- (box[["y1"]] - box[["y0"]]) * height
  pad <- margin * max(w, h)

  c(
    x0 = max(0, box[["x0"]] - pad / width),
    x1 = min(1, box[["x1"]] + pad / width),
    y0 = max(0, box[["y0"]] - pad / height),
    y1 = min(1, box[["y1"]] + pad / height)
  )
}

svg_crop <- \(to_svg, margin = .crop_margin, box = svg_ink_box(to_svg)) {
  lines <- readLines(to_svg)
  header <- grep("<svg[ >]", lines)[1]

  if (is.na(header)) {
    return(invisible(FALSE))
  }

  quoted <- "\\s*=\\s*['\"]([^'\"]*)['\"]"

  view_box <-
    lines[header] |>
    str_extract(paste0("viewBox", quoted), group = 1) |>
    str_squish() |>
    strsplit(" ") |>
    unlist() |>
    as.numeric()

  if (length(view_box) != 4 || anyNA(view_box) || any(view_box[3:4] <= 0)) {
    return(invisible(FALSE))
  }

  if (is.null(box)) {
    return(invisible(FALSE))
  }

  padded <- .crop_box(box, margin, view_box[3], view_box[4])

  cropped <- c(
    view_box[1] + padded[["x0"]] * view_box[3],
    view_box[2] + padded[["y0"]] * view_box[4],
    (padded[["x1"]] - padded[["x0"]]) * view_box[3],
    (padded[["y1"]] - padded[["y0"]]) * view_box[4]
  )

  if (isTRUE(all.equal(cropped, view_box, tolerance = 1e-6))) {
    return(invisible(FALSE))
  }

  resize <- \(svg, attribute, index) {
    declared <- str_extract(svg, paste0(attribute, quoted), group = 1)
    value <- as.numeric(str_extract(declared, "^[0-9.]+"))

    if (is.na(value)) {
      return(svg)
    }

    unit <- str_remove(declared, "^[0-9.]+")
    scaled <- cropped[index] * value / view_box[index]

    str_replace(
      svg,
      paste0(attribute, quoted),
      sprintf("%s='%.2f%s'", attribute, scaled, unit)
    )
  }

  lines[header] <-
    lines[header] |>
    str_replace(
      paste0("viewBox", quoted),
      sprintf(
        "viewBox='%.2f %.2f %.2f %.2f'",
        cropped[1],
        cropped[2],
        cropped[3],
        cropped[4]
      )
    ) |>
    resize("width", 3L) |>
    resize("height", 4L)

  background <- grep("<rect width='100%' height='100%'", lines, fixed = TRUE)[1]

  if (!is.na(background)) {
    lines[background] <- sub(
      "<rect ",
      sprintf("<rect x='%.2f' y='%.2f' ", cropped[1], cropped[2]),
      lines[background],
      fixed = TRUE
    )
  }

  writeLines(lines, to_svg)

  invisible(TRUE)
}
