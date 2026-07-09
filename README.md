# 中东亚马逊仓库索赔整理

一个纯静态 WebApp，用于上传亚马逊中东站盘存表和赔偿表，识别仓库残损可索赔、已索赔和无法索赔的库存流水。

## 使用

直接打开 `index.html`，或部署到 GitHub Pages。

上传文件要求：

- 盘存表：读取 `sheet1` / `Sheet1`，字段包含店铺、发货日期、交易编号、MSKU、FNSKU、标题、运营中心、数量、原因、库存属性。
- 赔偿表：读取 `sheet1` / `Sheet1`，字段包含时间、赔偿编号、原因、MSKU、FNSKU、金额、赔偿数量。

## 当前规则

- 主入口：库存属性为 `WAREHOUSE_DAMAGED`，原因是 `Unsellable/unfulfillable inventory`，且数量为正数。
- 无法索赔：如果同组最近有 `WAREHOUSE_DAMAGED / Inventory found`，并且数量刚好与 `Unsellable/unfulfillable inventory` 抵消，例如 `+1` 对 `-1`，则标记为无法索赔。
- 可以索赔：如果 `Unsellable/unfulfillable inventory` 没有被最近的 `Inventory found` 精确抵消，且没有匹配到赔偿记录，则标记为可以索赔。
- 已经索赔：如果同 FNSKU/MSKU 在日期窗口内匹配到足够数量的 `Damaged_Warehouse` 赔偿，则标记为已经索赔。
- `Transfer to holding account` 不纳入数量统计；但同组出现它时，仍会在详情里提示必须核查赔偿记录。
- 补充入口：库存属性为 `SELLABLE`，原因是 `Damaged at Amazon fulfillment center` 的扣除，且同组没有 `WAREHOUSE_DAMAGED / Unsellable/unfulfillable inventory` 相关数据时，标记为可以索赔。
- `CustomerReturn` 不参与仓库残损已赔判断。
