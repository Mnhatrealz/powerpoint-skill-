# OpenXML `p159:morph` & Slide Transition Specification

## 1. Mandatory `<p:sld>` Child Order (ISO/IEC 29500)

In PowerPoint `.pptx` slide XML (`ppt/slides/slideN.xml`), child elements inside `<p:sld>` must appear in exact schema order:

1. `<p:cSld>`
2. `<p:clrMapOvr>`
3. `<mc:AlternateContent>` (wrapping `<p:transition>`)
4. `<p:timing>` (optional)
5. `<p:extLst>` (optional)

Inserting `<mc:AlternateContent>` with `clrMapOvr.addnext(alt)` prevents PowerPoint "Repair file" prompts.

## 2. Morph Transition XML Structure

```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice Requires="p159" xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                  spd="med" advClick="1" p14:dur="1150">
      <p159:morph option="byObject"/>
    </p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  spd="med" advClick="1">
      <p:fade/>
    </p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

## 3. Explicit Actor Matching (`!!` Prefix)

- Prefix matching objects across consecutive slides with `!!` (e.g., `!!wall_panel`, `!!rib1`, `!!photo_P1`, `!!stk_plane`).
- Never assign the same `!!` name to two shapes on the same slide.
- For animated multi-slide intros, add `advTm="1800"` (milliseconds) on intermediate `<p:transition>` nodes (both `<mc:Choice>` and `<mc:Fallback>`) so one click on Slide 1 plays the sequence seamlessly.
