function Math(math)
    -- Word 公式末尾的显式空格会使 Markdown 写出无法闭合的内联公式。
    local equation = math.text
    while equation:match("\\[ \t]+$") do
        equation = equation:gsub("\\[ \t]+$", "")
    end
    math.text = equation
    return math
end
