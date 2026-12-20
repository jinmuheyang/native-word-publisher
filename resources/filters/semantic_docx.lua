-- semantic_docx.lua
-- Reusable Pandoc 3.x Lua filter for high-craft native Word (.docx) pipelines.
-- 1. Wraps BlockQuote and semantic Divs (.callout / .summary / .note / .warning) with
--    sentinel paragraphs for native 1x1 Word container tables.
-- 2. Converts inline HTML <br> tags into native Word line breaks.
-- 3. Supports fine-grained human-craft layout directives:
--      ::: {.pagebreak}
--      ::: {.landscape} ... :::
--      ::: {.align-right} / {.align-center} / {.align-left} / {.signature} ... :::
--      ::: {.keep-together} ... :::
--      ::: {.meta} ... :::
--      ::: {.table style="grid" widths="20,50,30" bleed="false" header-bg="#F3F4F6"} ... :::
--      [text]{color="#B91C1C" bold="true" italic="false" size="11pt" font="黑体" bg="#FEF3C7"}

local function make_marker(text)
  return pandoc.Para({ pandoc.Str(text) })
end

local function has_class(el, name)
  for _, cls in ipairs(el.classes) do
    if cls == name then
      return true
    end
  end
  return false
end

local function encode_attrs(tbl)
  local parts = {}
  local keys = {}
  for k, _ in pairs(tbl) do
    table.insert(keys, k)
  end
  table.sort(keys)
  for _, k in ipairs(keys) do
    local v = tostring(tbl[k] or "")
    v = v:gsub(";", " "):gsub("@", "")
    if v ~= "" then
      table.insert(parts, k .. "=" .. v)
    end
  end
  return table.concat(parts, ";")
end

local IMAGE_REWRITE_MAP = nil
do
  local map_path = os.getenv("NWP_IMAGE_REWRITE_JSON")
  if map_path and map_path ~= "" then
    local f = io.open(map_path, "r")
    if f then
      local raw = f:read("*a")
      f:close()
      local ok, decoded = pcall(pandoc.json.decode, raw)
      if ok and type(decoded) == "table" then
        IMAGE_REWRITE_MAP = decoded
      end
    end
  end
end

function Image(el)
  if IMAGE_REWRITE_MAP and IMAGE_REWRITE_MAP[el.src] then
    el.src = IMAGE_REWRITE_MAP[el.src]
    return el
  end
  return nil
end

function RawInline(el)
  if el.format == "html" and el.text:match("^%s*<br%s*/?>%s*$") then
    return pandoc.LineBreak()
  end
  return nil
end

function BlockQuote(el)
  local blocks = { make_marker("@@CALLOUT_BEGIN:quote@@") }
  for _, b in ipairs(el.content) do
    table.insert(blocks, b)
  end
  table.insert(blocks, make_marker("@@CALLOUT_END@@"))
  return blocks
end

function Span(el)
  local attrs = {}
  local any_attr = false
  for _, k in ipairs({ "color", "bold", "italic", "size", "font", "font-cjk", "font-latin", "bg" }) do
    if el.attributes[k] and el.attributes[k] ~= "" then
      attrs[k] = el.attributes[k]
      any_attr = true
    end
  end
  if not any_attr then
    return nil
  end
  local spec = encode_attrs(attrs)
  local out = { pandoc.Str("@@NWP_SPAN_BEGIN:" .. spec .. "@@") }
  for _, inl in ipairs(el.content) do
    table.insert(out, inl)
  end
  table.insert(out, pandoc.Str("@@NWP_SPAN_END@@"))
  return out
end

function Div(el)
  -- Explicit page break
  if has_class(el, "pagebreak") or has_class(el, "page-break") then
    return { make_marker("@@NWP_PAGEBREAK@@") }
  end

  -- Landscape section wrapper
  if has_class(el, "landscape") then
    local blocks = { make_marker("@@NWP_LANDSCAPE_BEGIN@@") }
    for _, b in ipairs(el.content) do
      table.insert(blocks, b)
    end
    table.insert(blocks, make_marker("@@NWP_LANDSCAPE_END@@"))
    return blocks
  end

  -- Explicit metadata info card wrapper (2-col or 4-col key-value tables)
  if has_class(el, "meta") or has_class(el, "doc-meta") then
    local blocks = { make_marker("@@NWP_META_BEGIN@@") }
    for _, b in ipairs(el.content) do
      table.insert(blocks, b)
    end
    table.insert(blocks, make_marker("@@NWP_META_END@@"))
    return blocks
  end

  -- Per-table styling override wrapper
  if has_class(el, "table") or has_class(el, "table-style") then
    local attrs = {}
    for _, k in ipairs({ "style", "widths", "bleed", "header-bg", "align" }) do
      if el.attributes[k] and el.attributes[k] ~= "" then
        attrs[k] = el.attributes[k]
      end
    end
    local blocks = { make_marker("@@NWP_TABLE_BEGIN:" .. encode_attrs(attrs) .. "@@") }
    for _, b in ipairs(el.content) do
      table.insert(blocks, b)
    end
    table.insert(blocks, make_marker("@@NWP_TABLE_END@@"))
    return blocks
  end

  -- Block alignment / signature / keep-together wrappers
  local blk_attrs = {}
  local is_block_dir = false
  if has_class(el, "align-right") then
    blk_attrs["align"] = "right"
    blk_attrs["indent"] = "0"
    is_block_dir = true
  elseif has_class(el, "align-center") then
    blk_attrs["align"] = "center"
    blk_attrs["indent"] = "0"
    is_block_dir = true
  elseif has_class(el, "align-left") then
    blk_attrs["align"] = "left"
    blk_attrs["indent"] = "0"
    is_block_dir = true
  elseif has_class(el, "signature") then
    blk_attrs["align"] = "right"
    blk_attrs["indent"] = "0"
    blk_attrs["before"] = "240"
    blk_attrs["keep_together"] = "1"
    is_block_dir = true
  end
  if has_class(el, "keep-together") then
    blk_attrs["keep_together"] = "1"
    is_block_dir = true
  end
  if is_block_dir then
    for _, k in ipairs({ "align", "before", "after", "indent" }) do
      if el.attributes[k] and el.attributes[k] ~= "" then
        blk_attrs[k] = el.attributes[k]
      end
    end
    local blocks = { make_marker("@@NWP_BLOCK_BEGIN:" .. encode_attrs(blk_attrs) .. "@@") }
    for _, b in ipairs(el.content) do
      table.insert(blocks, b)
    end
    table.insert(blocks, make_marker("@@NWP_BLOCK_END@@"))
    return blocks
  end

  -- Semantic callout containers
  local kind = nil
  for _, cls in ipairs(el.classes) do
    if cls == "callout" or cls == "summary" or cls == "note" or cls == "warning" then
      kind = cls
      break
    end
  end
  if kind then
    local title = el.attributes["title"] or ""
    local blocks = { make_marker("@@CALLOUT_BEGIN:" .. kind .. ":" .. title .. "@@") }
    for _, b in ipairs(el.content) do
      table.insert(blocks, b)
    end
    table.insert(blocks, make_marker("@@CALLOUT_END@@"))
    return blocks
  end
  return nil
end
