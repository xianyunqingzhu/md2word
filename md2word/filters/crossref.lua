-- 先收集全篇编号，再替换引用，因此可以引用后面的章节和图表。
local prefixes = {sec = "heading", fig = "figure", tbl = "table", eq = "equation"}

local function read_setting(meta, key)
    return pandoc.utils.stringify(assert(meta["md2word." .. key], "缺少设置 " .. key))
end

local function render(pattern, values)
    return (pattern:gsub("{([%w_]+)}", function(key)
        return tostring(assert(values[key], "未知编号字段 " .. key))
    end))
end

local function tail_label(inlines, prefix)
    local last = inlines[#inlines]
    if not last or last.t ~= "Str" then return nil end
    local label = last.text:match("^{#(" .. prefix .. ":[%w%-]+)}$")
    if label then
        inlines:remove()
        while #inlines > 0 and
            (inlines[#inlines].t == "Space" or inlines[#inlines].t == "SoftBreak") do
            inlines:remove()
        end
    end
    return label
end

local function prefix_text(inlines, number, separator)
    if separator ~= "" then
        inlines:insert(1, separator == " " and pandoc.Space() or pandoc.Str(separator))
    end
    inlines:insert(1, pandoc.Str(number))
end

local function write_data(targets, errors, images, references)
    -- 使用 Pandoc 自带的 JSON writer，兼容尚无 pandoc.json 模块的 3.0。
    local data = pandoc.Pandoc({}, {
        targets = pandoc.MetaList(targets),
        errors = pandoc.MetaList(errors),
        images = pandoc.MetaList(images),
        references = pandoc.MetaList(references),
    })
    local file = assert(io.open("filter-data.json", "wb"))
    assert(file:write(pandoc.write(data, "json")))
    assert(file:close())
end

function Pandoc(doc)
    local function setting(key) return read_setting(doc.meta, key) end
    local function option(key)
        local value = doc.meta["md2word." .. key]
        return value and pandoc.utils.stringify(value)
    end
    local function numbering(key) return setting("numbering." .. key) end
    local separator = numbering("label_separator")
    local by_chapter = option("numbering.scope") ~= "document"
    local description = {chapter = 0, section = 0, subsection = 0}
    local counts = {figure = 0, table = 0, equation = 0}
    local targets, errors, images, references = {}, {}, {}, {}
    local labels, anchors, by_marker = {}, {}, {}
    local division_styles = {
        abstract = setting("style.abstract"),
        ["abstract-en"] = option("style.abstract_en") or setting("style.abstract"),
        keywords = setting("style.keywords"),
        ["keywords-en"] = option("style.keywords_en") or setting("style.keywords"),
        ["table-note"] = setting("style.table_note"),
    }
    local equation_style = setting("style.equation")
    local citation_style = setting("style.citation")
    local acknowledgment = setting("acknowledgments")
    local bibliography_title = option("bibliography_title")
    local unnumbered_title = option("numbering.unnumbered_heading")
    local unnumbered_role = option("numbering.unnumbered_role")
    -- 让 citeproc 按实际排出的段落顺序分配文献编号。
    local matter_order = option("matter_order")
    doc.meta["md2word.matter_order"] = nil
    local groups = {body = pandoc.List(), acknowledgments = pandoc.List()}
    local current = "body"
    for _, block in ipairs(doc.blocks) do
        local key
        if block.t == "Div" then
            for _, class in ipairs(block.classes) do
                if class ~= "table-note" and division_styles[class] then key = class; break end
            end
        elseif block.t == "Header" and block.level == 1 then
            current = block.classes:includes("unnumbered") and pandoc.utils.stringify(block.content) == acknowledgment
                and "acknowledgments" or "body"
        end
        key = key or current
        groups[key] = groups[key] or pandoc.List()
        groups[key]:insert(block)
    end
    doc.blocks = pandoc.List()
    for key in matter_order:gmatch("[^,]+") do
        doc.blocks:extend(groups[key] or {})
    end
    if bibliography_title then
        doc.blocks:insert(pandoc.Header(1, {pandoc.Str(bibliography_title)},
                                        pandoc.Attr("", {"md2word-bibliography"})))
        doc.blocks:insert(pandoc.Div({}, pandoc.Attr("refs")))
    end

    local function report(kind, label, chapter)
        errors[#errors + 1] = {kind = kind, label = label, chapter = tostring(chapter)}
    end

    local function target(kind, id, number, role)
        local marker = "md2word_xref_" .. (#targets + 1)
        local prefix = kind == "heading" and "sec" or kind == "figure" and "fig"
            or kind == "table" and "tbl" or "eq"
        local label = id:match("^" .. prefix .. ":.+") or ""
        if kind == "heading" and label == "" then
            -- 下划线开头的后缀与写作规范允许的手写标签区分。
            label = "sec:_heading-" .. (#targets + 1)
        end
        local record = {
            label = label,
            number = number,
            type = kind,
            chapter = tostring(description.chapter),
            marker = marker,
            role = role or "",
        }
        if label ~= "" then
            if labels[label] then
                report("duplicate_label", label, description.chapter)
            else
                labels[label] = record
            end
        end
        if id ~= "" and not anchors[id] then anchors[id] = marker end
        targets[#targets + 1] = record
        by_marker[marker] = record
        return marker
    end

    local levels = {"chapter", "section", "subsection"}
    local function header(block)
        local level = block.level
        local title = pandoc.utils.stringify(block.content)
        local unnumbered = block.classes:includes("unnumbered") or (level == 1 and title == unnumbered_title)
        local role = level <= #levels and ("heading_" .. level) or ""
        if block.classes:includes("md2word-bibliography") then
            role = "bibliography_title"
        elseif level == 1 and title == unnumbered_title and unnumbered_role then
            role = unnumbered_role
        elseif unnumbered and level == 1 and title == acknowledgment then
            role = "acknowledgments_title"
        end
        local number = ""
        if not unnumbered and level <= #levels then
            description[levels[level]] = description[levels[level]] + 1
            for i = level + 1, #levels do description[levels[i]] = 0 end
            if level == 1 and by_chapter then counts = {figure = 0, table = 0, equation = 0} end
            number = render(numbering("heading_" .. level), description)
            prefix_text(block.content, number, separator)
        end
        block.identifier = target("heading", block.identifier, number, role)
        if role == "acknowledgments_title" and not bibliography_title then
            -- citeproc 把参考文献写在致谢之前。
            return {pandoc.Div({}, pandoc.Attr("refs")), block}
        end
        return block
    end

    local function next_number(kind)
        counts[kind] = counts[kind] + 1
        return render(numbering(kind), {chapter = description.chapter, n = counts[kind]})
    end

    local function caption(block, kind, prefix)
        local caption_blocks = block.caption.long
        if #caption_blocks == 0 then return nil end
        local label = tail_label(caption_blocks[#caption_blocks].content, prefix)
            or block.identifier
        local number = next_number(kind)
        prefix_text(caption_blocks[1].content, number, separator)
        block.caption.long = caption_blocks
        local marker = target(kind, label, number)
        local english = block.attributes.en
        block.attributes.en = nil
        if kind == "figure" then
            block = block:walk {Image = function(image)
                english = english or image.attributes.en
                image.attributes.en = nil
                return image
            end}
        end
        if option("caption." .. kind .. "_en") then
            local record = by_marker[marker]
            record.caption_number_en = render(setting("caption." .. kind .. "_en"),
                                              {chapter = description.chapter, n = counts[kind]})
            if english and english:match("%S") then
                record.caption_en = record.caption_number_en .. separator .. english:match("^%s*(.-)%s*$")
            else
                report("missing_english_caption", label ~= "" and label or number, description.chapter)
            end
        end
        -- 早期 Pandoc 3.x 的 DOCX writer 不会把图的标识直接写成书签。
        block.identifier = ""
        return pandoc.Div({block}, pandoc.Attr(marker)), false
    end

    local function formula(block)
        local inlines = block.content
        if #inlines == 0 or inlines[1].t ~= "Math" or inlines[1].mathtype ~= "DisplayMath" then
            return nil
        end
        local label
        if #inlines == 2 or (#inlines == 3 and
            (inlines[2].t == "Space" or inlines[2].t == "SoftBreak")) then
            label = tail_label(inlines, "eq")
        end
        if #inlines ~= 1 then return nil end
        local marker = label and target("equation", label, next_number("equation")) or ""
        return pandoc.Div({pandoc.Para(inlines)},
            pandoc.Attr(marker, {}, {["custom-style"] = equation_style})), false
    end

    doc = doc:walk {
        traverse = "topdown",
        Header = header,
        Figure = function(block) return caption(block, "figure", "fig") end,
        Table = function(block) return caption(block, "table", "tbl") end,
        Para = formula,
        Div = function(block)
            if block.identifier:match("^md2word_part_%d+$") then
                description = {chapter = 0, section = 0, subsection = 0}
                if by_chapter then counts = {figure = 0, table = 0, equation = 0} end
            end
            for _, class in ipairs(block.classes) do
                local style = division_styles[class]
                if style then
                    block.attributes["custom-style"] = style
                    if class ~= "table-note" then
                        block.identifier = "md2word_" .. class:gsub("%-", "_")
                    end
                    return block
                end
            end
        end,
    }

    local chapter = 0
    local function styled_citation(cite)
        return pandoc.Span({cite}, pandoc.Attr("", {}, {["custom-style"] = citation_style}))
    end
    local function reference(cite)
        local has_crossref = false
        for _, item in ipairs(cite.citations) do
            if prefixes[item.id:match("^(%a+):")] then has_crossref = true end
        end
        if not has_crossref then return styled_citation(cite), false end

        local out, literature = pandoc.List(), pandoc.List()
        local function separate()
            if #out > 0 then
                out:insert(pandoc.Str(numbering("citation_list_separator")))
                out:insert(pandoc.Space())
            end
        end
        local function flush_literature()
            if #literature > 0 then
                separate()
                out:insert(styled_citation(pandoc.Cite({}, literature)))
                literature = pandoc.List()
            end
        end
        for _, item in ipairs(cite.citations) do
            local kind = prefixes[item.id:match("^(%a+):")]
            if kind then
                flush_literature()
                separate()
                out:extend(item.prefix)
                local record = labels[item.id]
                local text = "??"
                if not record then
                    report("undefined_reference", item.id, chapter)
                elseif record.number == "" then
                    report("unnumbered_reference", item.id, chapter)
                elseif kind == "heading" or kind == "equation" then
                    text = render(numbering(kind .. "_reference"), record)
                else
                    text = record.number
                end
                if record and record.number ~= "" then
                    local marker = "md2word_ref_" .. (#references + 1)
                    references[#references + 1] = {label = item.id, marker = marker}
                    out:insert(pandoc.Span({pandoc.Str(text)}, pandoc.Attr(marker)))
                else
                    out:insert(pandoc.Str(text))
                end
                out:extend(item.suffix)
            else
                literature:insert(item)
            end
        end
        flush_literature()
        return out, false
    end

    doc = doc:walk {
        traverse = "topdown",
        Header = function(block)
            local record = by_marker[block.identifier]
            if record then chapter = tonumber(record.chapter) end
        end,
        Div = function(block)
            if block.identifier:match("^md2word_part_%d+$") then chapter = 0 end
        end,
        Cite = reference,
        Image = function(image)
            images[#images + 1] = image.attributes.width or ""
        end,
        Link = function(link)
            local original = link.target:match("^#(.+)")
            if original and anchors[original] then
                link.target = "#" .. anchors[original]
                return link
            end
        end,
    }
    write_data(targets, errors, images, references)
    return doc
end
