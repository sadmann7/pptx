import {
  BarChart,
  CandlestickChart,
  CustomChart,
  LineChart,
  PieChart,
  RadarChart,
  ScatterChart,
} from "echarts/charts";
import {
  GraphicComponent,
  GridComponent,
  LegendComponent,
  TitleComponent,
  TooltipComponent,
} from "echarts/components";
import { init as initECharts, use as registerCharts } from "echarts/core";
import { CanvasRenderer } from "echarts/renderers";

// Registering at the top level would be a side effect, which bundlers drop from this package.
export function init(
  ...args: Parameters<typeof initECharts>
): ReturnType<typeof initECharts> {
  registerCharts([
    BarChart,
    LineChart,
    PieChart,
    RadarChart,
    ScatterChart,
    CandlestickChart,
    CustomChart,
    GraphicComponent,
    GridComponent,
    LegendComponent,
    TitleComponent,
    TooltipComponent,
    CanvasRenderer,
  ]);
  return initECharts(...args);
}
