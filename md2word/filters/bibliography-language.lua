-- Pandoc 的 citeproc 使用 CSL 默认语言，保留原 CSL，只替换英文条目的省略词。
function Pandoc(doc)
    local languages = {}
    for _, item in ipairs(pandoc.utils.references(doc)) do
        local language = item.language and pandoc.utils.stringify(item.language):lower() or ""
        if (language == "en" or language:match("^en[-_]")) and #(item.author or {}) > 3 then
            languages["ref-" .. item.id] = true
        end
    end
    local original = pandoc.utils.stringify(doc.meta["md2word.bibliography.et_al_base"])
    local english = pandoc.utils.stringify(doc.meta["md2word.bibliography.et_al_english"])
    doc.meta["md2word.bibliography.et_al_base"] = nil
    doc.meta["md2word.bibliography.et_al_english"] = nil
    return doc:walk {Div = function(entry)
        if entry.classes:includes("csl-entry") and languages[entry.identifier] then
            local replaced = false
            return entry:walk {Str = function(word)
                if not replaced and (word.text == original or word.text == original .. ".") then
                    replaced = true
                    return pandoc.Str(english .. word.text:sub(#original + 1))
                end
            end}
        end
    end}
end
