--- === PptxToolkit ===
---
--- Merge several PowerPoint (.pptx) decks into one, or compress a deck
--- by shrinking its embedded images, from Hammerspoon. Processing is
--- fully local via the pptx-toolkit CLI (`pip install pptx-toolkit`);
--- files are never uploaded. The same tools run in the browser at
--- [https://aippt.org/merge-ppt](https://aippt.org/merge-ppt) and
--- [https://aippt.org/compress-ppt](https://aippt.org/compress-ppt).
---
--- Download: [https://github.com/Hammerspoon/Spoons/raw/master/Spoons/PptxToolkit.spoon.zip](https://github.com/Hammerspoon/Spoons/raw/master/Spoons/PptxToolkit.spoon.zip)

local obj = {}
obj.__index = obj

-- Metadata
obj.name = "PptxToolkit"
obj.version = "1.0"
obj.author = "Jimmy <contact@aippt.org>"
obj.homepage = "https://aippt.org/merge-ppt"
obj.license = "MIT - https://opensource.org/licenses/MIT"

--- PptxToolkit.command
--- Variable
--- Path to the pptx-toolkit executable. Defaults to searching common
--- install locations; set this if `pip install pptx-toolkit` put it
--- somewhere else.
obj.command = nil

local function findCommand()
  if obj.command then return obj.command end
  local candidates = {
    "/opt/homebrew/bin/pptx-toolkit",
    "/usr/local/bin/pptx-toolkit",
    os.getenv("HOME") .. "/.local/bin/pptx-toolkit",
  }
  for _, path in ipairs(candidates) do
    if hs.fs.attributes(path) then return path end
  end
  return nil
end

local function run(args, done)
  local exe = findCommand()
  if not exe then
    hs.alert.show("pptx-toolkit not found — install with: pip install pptx-toolkit")
    return
  end
  hs.task.new(exe, function(exitCode, stdOut, stdErr)
    if exitCode == 0 then
      hs.alert.show((stdOut ~= "" and stdOut) or "Done")
    else
      hs.alert.show("pptx-toolkit failed: " .. (stdErr ~= "" and stdErr or exitCode))
    end
    if done then done(exitCode) end
  end, args):start()
end

--- PptxToolkit:compress(file)
--- Method
--- Compress the .pptx deck at `file`, writing `<name>-small.pptx`
--- next to it. Embedded images are downscaled and re-encoded locally;
--- layout, text and slide order are untouched.
function obj:compress(file)
  local output = file:gsub("%.pptx$", "") .. "-small.pptx"
  run({ "compress", file, "-o", output })
  return self
end

--- PptxToolkit:merge(files)
--- Method
--- Merge the .pptx decks in the `files` table, in order, writing
--- `combined.pptx` next to the first deck. The first deck provides
--- the theme, slide size and master layouts.
function obj:merge(files)
  local dir = files[1]:match("^(.*)/[^/]*$") or "."
  local args = { "merge" }
  for _, file in ipairs(files) do table.insert(args, file) end
  table.insert(args, "-o")
  table.insert(args, dir .. "/combined.pptx")
  run(args)
  return self
end

--- PptxToolkit:finderSelection()
--- Method
--- Compress the single .pptx selected in Finder, or merge the
--- selected .pptx decks when two or more are selected.
function obj:finderSelection()
  local ok, result = hs.osascript.applescript(
    'tell application "Finder" to get POSIX path of (selection as alias list)')
  if not ok or not result then
    hs.alert.show("Select .pptx file(s) in Finder first")
    return self
  end
  local files = {}
  for path in tostring(result):gmatch("[^\n,]+") do
    path = path:match("^%s*(.-)%s*$")
    if path:lower():match("%.pptx$") then table.insert(files, path) end
  end
  if #files == 1 then
    self:compress(files[1])
  elseif #files >= 2 then
    self:merge(files)
  else
    hs.alert.show("Select .pptx file(s) in Finder first")
  end
  return self
end

--- PptxToolkit:bindHotkeys(mapping)
--- Method
--- Binds hotkeys for PptxToolkit. Supported keys:
---  * finderSelection - compress/merge the .pptx file(s) selected in Finder
function obj:bindHotkeys(mapping)
  local def = {
    finderSelection = function() self:finderSelection() end,
  }
  hs.spoons.bindHotkeysToSpec(def, mapping)
  return self
end

return obj
