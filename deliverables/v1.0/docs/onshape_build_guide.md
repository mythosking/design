# Onshape 建模指南

- #deckLength = 1150 mm，平板有效长度
- #deckWidth = 700 mm，平板有效宽度
- #deckHeight = 310 mm，甲板离地
- #wheelDia = 508 mm，20寸轮外径近似值
- #sideBeamGap = 40 mm，双4040叠梁中心距
- #cargoWallHeight = 260 mm，围兜高度
- #bikeWheelbase = 860 mm，童车轴距
- #headAngle = 69.5 deg，头管角
- #seatAngle = 72 deg，立管角

## 推荐建模顺序

1. 建立全局变量和基准草图
2. 在 Part Studio 1 建双 4040 侧梁骨架与前后桥骨架
3. 在 Part Studio 2 建 6 mm 板件草图，并直接导入 DXF 对照
4. 在 Part Studio 3 建甲板与侧框
5. 创建 Assembly，插入四套配置：Cargo / Flatbed / Folded / KidsBike
6. 对四套配置分别出 exploded view 和 BOM