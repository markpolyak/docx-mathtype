-- collect.lua — TeX формул в порядке документа (для картинок объектов Equation 3.0).
-- Файл списка — метаданные docx-mathtype-collect. Выделенные формулы — с префиксом \displaystyle.
-- Запускать последним фильтром: формулы, которые до него стали текстом, в список не попадут.

function Pandoc(doc)
  local out = doc.meta["docx-mathtype-collect"]
  if not out then return nil end
  out = pandoc.utils.stringify(out)
  doc.meta["docx-mathtype-collect"] = nil
  local list = {}
  -- описание картинки (alt) повторяет подпись рисунка, а в .docx идёт простым текстом —
  -- формулы в нём не считаются
  doc.blocks:walk({ Image = function(el) el.caption = {}; return el end }):walk({ Math = function(el)
    local t = el.text:gsub("^%s+", ""):gsub("%s+$", "")
    if el.mathtype == "DisplayMath" then t = "\\displaystyle " .. t end
    list[#list + 1] = t
  end })
  -- Windows: путь с кириллицей io.open может не открыть — тогда TeX берётся из формул Word
  local f = io.open(out, "w")
  if not f then return doc end
  f:write(pandoc.json.encode(list))
  f:close()
  return doc
end
