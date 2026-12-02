把 dwg2dxf.exe 放在这个目录，技能就会自动用它转 DWG。

dwg2dxf 来自 LibreDWG（GNU 项目，GPL，免费）：
  https://www.gnu.org/software/libredwg/

技能会自动探测，顺序是：
  1. ODA File Converter（装了就用，最可靠）
  2. dwg2dxf（PATH 里或本目录下）
  3. AutoCAD 的 accoreconsole（装了 CAD 就能用）

三个都没有时，才会要求用户把图纸另存为 DXF。
