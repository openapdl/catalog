# v3 正方形 BUMP 與實際離邊距離

## 前言｜BUMP 模型簡化

封裝模型中的 BUMP 數量多，逐顆建立細部輪廓會增加幾何前處理與網格設定的工作量。為了簡化封裝模型，本報告以規則的正方形 BUMP 陣列表示 UNDERFILL 區域內的 BUMP，並以顆數、平面總面積及離邊距離描述簡化後的配置。

- **簡化幾何**　以相同尺寸的正方形表示每顆 BUMP，統一幾何形狀，方便建立陣列與設定網格。
- **保留面積**　依模型設定的總顆數與平面總面積換算單顆邊長，使簡化前後的 BUMP 平面總面積一致。
- **控制排列**　直接指定 X、Y 方向的實際離邊距離，在相同 BUMP 顆數與總面積下比較不同排列。

相同的 BUMP 平面總面積可作為幾何簡化的比較基準。若報告需討論單顆 BUMP 邊緣的局部應力，應以細部模型驗證該區域的結果。

[draw_bump_edge_factor.mac](draw_bump_edge_factor.mac) 依照 UNDERFILL 的矩形範圍、BUMP 顆數與總面積，在全域 XY 平面（Z = 0）建立正方形 BUMP 面。巨集會切換至全域座標系，並將工作平面對齊全域 XY。UNDERFILL 外框及後續的面交疊處理由呼叫端負責。

## 呼叫方式

將巨集放在 MAPDL 工作目錄，在 `/PREP7` 中呼叫。

```apdl
DRAW_BUMP_EDGE_FACTOR,UFILL_X1,UFILL_Y1,UFILL_W,UFILL_L,BUMP_COUNT_X,BUMP_COUNT_Y,TOTAL_BUMP_AREA,BUMP_MARGIN_X,BUMP_MARGIN_Y
```

| 巨集參數 | 呼叫端變數 | 功能 |
| --- | --- | --- |
| `ARG1` | `UFILL_X1` | UNDERFILL 左下角 X 座標 |
| `ARG2` | `UFILL_Y1` | UNDERFILL 左下角 Y 座標 |
| `ARG3` | `UFILL_W` | X 方向寬度 |
| `ARG4` | `UFILL_L` | Y 方向長度 |
| `ARG5` | `BUMP_COUNT_X` | X 方向顆數，請填正整數 |
| `ARG6` | `BUMP_COUNT_Y` | Y 方向顆數，請填正整數 |
| `ARG7` | `TOTAL_BUMP_AREA` | 所有 BUMP 的平面面積總和。設為 0 時直接返回 |
| `ARG8` | `BUMP_MARGIN_X` | 左、右兩側各自的離邊距離 |
| `ARG9` | `BUMP_MARGIN_Y` | 上、下兩側各自的離邊距離 |

寬度、長度與座標使用相同的長度單位，總面積使用該單位的平方。寬或長小於等於 0、任一方向顆數小於 1、總面積為負或超過參考區域面積時，巨集會輸出訊息並返回。

## 正方形 BUMP 的邊長

單顆 BUMP 的面積等於總面積除以總顆數。寬和長都取單顆面積的平方根，因此每顆 BUMP 都是正方形，總面積維持設定值。

```apdl
BUF_COUNT=ARG5*ARG6
BUF_AREA=ARG7/BUF_COUNT
BUF_W=SQRT(BUF_AREA)
BUF_H=BUF_W
```

UNDERFILL 的寬和長用來計算排列間距及檢查空間。若邊長超過任一方向的格位尺寸，巨集會輸出訊息並返回。

## 離邊距離與相鄰間距

離邊距離從最外側 BUMP 的外緣量到 UNDERFILL 邊界，使用與模型座標相同的長度單位。X 方向的留邊套用到左、右兩側，Y 方向的留邊套用到上、下兩側。某方向設為 0 時，該方向的最外側 BUMP 會貼齊邊界。

當某方向有兩顆以上時，依下列公式計算。相鄰間距為 0 時，該方向的相鄰 BUMP 會共邊。

- 可分配長度 = UNDERFILL 尺寸 − 該方向的 BUMP 顆數 × BUMP 邊長
- 相鄰間距 =（可分配長度 − 2 × 指定留邊）÷（該方向的 BUMP 顆數 − 1）

若留邊小於 0 或超過可分配長度的一半，巨集會指出有問題的方向並停止建立 BUMP。若某方向只有一顆，該方向的 BUMP 維持置中，輸入留邊必須等於可分配長度的一半。

## 範例

[bump_edge_factor_demo.txt](bump_edge_factor_demo.txt) 會先清空目前模型，以 `BLC4` 建立 UNDERFILL 外框，呼叫巨集畫 BUMP，最後以 `AOVLAP,ALL` 處理重疊面，並用 `LPLOT` 顯示線框。

```apdl
/INPUT,bump_edge_factor_demo,txt
```

範例的 UNDERFILL 為 7.3505 × 3.7870 mm，BUMP 為 5 × 5 顆，總面積為 4.67468986854161 mm²。單顆正方形 BUMP 約為 0.4324 × 0.4324 mm。以下為不同留邊設定的計算結果。

| 設定 | X 左右各留（mm） | Y 上下各留（mm） | X 相鄰間距（mm） | Y 相鄰間距（mm） |
| --- | ---: | ---: | ---: | ---: |
| 範例 | 0.20 | 0.10 | 1.1971 | 0.3562 |
| 左右貼邊 | 0 | 0.10 | 1.2971 | 0.3562 |
| 四側貼邊 | 0 | 0 | 1.2971 | 0.4062 |
