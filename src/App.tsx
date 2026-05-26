import { useEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import * as XLSX from 'xlsx';

type ProfileFinish = '银色阳极' | '黑色喷粉' | '香槟金';
type ConnectorMaterial = '铝合金' | '碳钢镀锌' | '304不锈钢';
type DoorMaterial = '无柜门' | '亚克力板' | '钢化玻璃' | '木纹板';
type BoardMaterial = '镀锌钢板' | '铝塑板' | '木纹板' | '亚克力板';
type DimensionDisplayMode = 'outer' | 'net' | 'both';
type ConfigSectionKey = 'size' | 'structure' | 'layer' | 'door' | 'panel' | 'material';
type ShellPanels = {
  left: boolean;
  right: boolean;
  top: boolean;
  bottom: boolean;
  back: boolean;
};
type ShellPanelMaterials = Record<keyof ShellPanels, BoardMaterial>;
type BoardMaterialCosts = Record<BoardMaterial, number>;
type ConnectorMaterialCosts = Record<ConnectorMaterial, number>;

type Config = {
  width: number;
  height: number;
  depth: number;
  layerThickness: number;
  columnCount: number;
  columnNetWidths: number[];
  columnLayers: number[];
  columnLayerHeights: number[][];
  doorSelections: boolean[][];
  shellPanels: ShellPanels;
  partitionPanels: boolean[];
  shellPanelMaterials: ShellPanelMaterials;
  partitionPanelMaterial: BoardMaterial;
  boardMaterialCosts: BoardMaterialCosts;
  connectorMaterialCosts: ConnectorMaterialCosts;
  profileFinish: ProfileFinish;
  connectorMaterial: ConnectorMaterial;
  doorMaterial: DoorMaterial;
};

type SavedPlan = {
  id: string;
  name: string;
  updatedAt: string;
  config: Config;
};

type MaterialLine = {
  name: string;
  spec: string;
  quantity: number;
  unit: string;
  total: string;
  note: string;
};

type ResizeHandleType = 'width' | 'height' | 'depth';
type DragResizeState = {
  type: ResizeHandleType;
  pointerId: number;
};
type DragDividerState = {
  dividerIndex: number;
  pointerId: number;
};
type DragHintState = {
  x: number;
  y: number;
  label: string;
};

const profileFinishes: ProfileFinish[] = ['银色阳极', '黑色喷粉', '香槟金'];
const connectorMaterials: ConnectorMaterial[] = ['铝合金', '碳钢镀锌', '304不锈钢'];
const doorMaterials: DoorMaterial[] = ['无柜门', '亚克力板', '钢化玻璃', '木纹板'];
const boardMaterials: BoardMaterial[] = ['镀锌钢板', '铝塑板', '木纹板', '亚克力板'];
const configSections: ConfigSectionKey[] = ['size', 'structure', 'layer', 'door', 'panel', 'material'];
const STORAGE_KEY = 'lvxingcai.savedPlans.v1';

const connectorCostMap: ConnectorMaterialCosts = {
  铝合金: 12,
  碳钢镀锌: 9,
  '304不锈钢': 16,
};

const doorCostMap: Record<Exclude<DoorMaterial, '无柜门'>, number> = {
  亚克力板: 86,
  钢化玻璃: 128,
  木纹板: 95,
};
const boardPanelCostMap: Record<BoardMaterial, number> = {
  镀锌钢板: 98,
  铝塑板: 82,
  木纹板: 74,
  亚克力板: 118,
};

function formatNumber(value: number) {
  return new Intl.NumberFormat('zh-CN', { maximumFractionDigits: 0 }).format(value);
}

function clamp(value: number, min: number, max: number) {
  return Math.min(max, Math.max(min, value));
}

function numberFromString(value: string, fallback: number) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function normalizeColumnLayers(columnCount: number, layers: number[] | undefined) {
  return Array.from({ length: columnCount }, (_, index) => {
    const fallback = index === 0 ? 4 : 1;
    return clamp(Math.round(layers?.[index] ?? fallback), 1, 8);
  });
}

function normalizeDoorSelections(columnCount: number, columnLayers: number[], selections: boolean[][] | undefined) {
  return Array.from({ length: columnCount }, (_, columnIndex) => {
    const layerCount = columnLayers[columnIndex] ?? 1;
    const sourceColumn = selections?.[columnIndex] ?? [];
    return Array.from({ length: layerCount }, (_, rowIndex) => sourceColumn[rowIndex] ?? true);
  });
}

function normalizeColumnLayerHeights(
  columnCount: number,
  columnLayers: number[],
  heights: number[][] | undefined,
  totalHeight: number,
) {
  return Array.from({ length: columnCount }, (_, columnIndex) => {
    const layerCount = columnLayers[columnIndex] ?? 1;
    const sourceColumn = heights?.[columnIndex] ?? [];
    const fallback = Math.max(80, Math.round(totalHeight / layerCount));
    return Array.from({ length: layerCount }, (_, rowIndex) => clamp(Math.round(sourceColumn[rowIndex] ?? fallback), 80, 2800));
  });
}

function normalizeShellPanels(panels: Partial<ShellPanels> | undefined): ShellPanels {
  return {
    left: panels?.left ?? true,
    right: panels?.right ?? true,
    top: panels?.top ?? true,
    bottom: panels?.bottom ?? true,
    back: panels?.back ?? true,
  };
}

function normalizePartitionPanels(columnCount: number, panels: boolean[] | undefined) {
  const dividerCount = Math.max(0, columnCount - 1);
  return Array.from({ length: dividerCount }, (_, index) => panels?.[index] ?? true);
}

function normalizeShellPanelMaterials(materials: Partial<ShellPanelMaterials> | undefined): ShellPanelMaterials {
  const fallback: BoardMaterial = '镀锌钢板';
  const normalize = (value: unknown) => (boardMaterials.includes(value as BoardMaterial) ? (value as BoardMaterial) : fallback);
  return {
    left: normalize(materials?.left),
    right: normalize(materials?.right),
    top: normalize(materials?.top),
    bottom: normalize(materials?.bottom),
    back: normalize(materials?.back),
  };
}

function normalizeBoardMaterialCosts(costs: Partial<BoardMaterialCosts> | undefined): BoardMaterialCosts {
  const normalize = (material: BoardMaterial) => clamp(Math.round(Number(costs?.[material] ?? boardPanelCostMap[material])), 20, 500);
  return {
    镀锌钢板: normalize('镀锌钢板'),
    铝塑板: normalize('铝塑板'),
    木纹板: normalize('木纹板'),
    亚克力板: normalize('亚克力板'),
  };
}

function normalizeConnectorMaterialCosts(costs: Partial<ConnectorMaterialCosts> | undefined): ConnectorMaterialCosts {
  const normalize = (material: ConnectorMaterial) => clamp(Math.round(Number(costs?.[material] ?? connectorCostMap[material])), 1, 200);
  return {
    铝合金: normalize('铝合金'),
    碳钢镀锌: normalize('碳钢镀锌'),
    '304不锈钢': normalize('304不锈钢'),
  };
}

function normalizeColumnNetWidths(columnCount: number, widths: number[] | undefined, fallbackWidth: number) {
  return Array.from({ length: columnCount }, (_, index) => clamp(Math.round(widths?.[index] ?? fallbackWidth), 40, 2600));
}

function normalizeLinkedTwoColumnWidths(widths: number[] | undefined, totalWidth: number, fallbackWidth: number) {
  const first = clamp(Math.round(widths?.[0] ?? fallbackWidth), 40, Math.max(40, totalWidth - 40));
  return [first, Math.max(40, totalWidth - first)];
}

function scaleColumnNetWidths(widths: number[] | undefined, columnCount: number, totalWidth: number, fallbackWidth: number) {
  const normalized = normalizeColumnNetWidths(columnCount, widths, fallbackWidth);
  const currentTotal = normalized.reduce((sum, current) => sum + current, 0);

  if (currentTotal <= 0) {
    return Array.from({ length: columnCount }, () => fallbackWidth);
  }

  const scaled = normalized.map((value) => Math.max(40, Math.round((value / currentTotal) * totalWidth)));
  const measuredTotal = scaled.reduce((sum, current) => sum + current, 0);

  if (scaled.length > 0 && measuredTotal !== totalWidth) {
    scaled[scaled.length - 1] += totalWidth - measuredTotal;
  }

  return scaled;
}

function buildNetLayerHeightList(totalHeight: number, layerCount: number, profileThickness: number, configuredHeights: number[]) {
  const netTotalHeight = Math.max(layerCount * 60, totalHeight - (layerCount + 1) * profileThickness);
  const configuredTotal = configuredHeights.reduce((sum, current) => sum + current, 0);

  if (configuredTotal <= 0) {
    const fallback = Math.floor(netTotalHeight / Math.max(1, layerCount));
    return Array.from({ length: layerCount }, (_, index) => (index === layerCount - 1 ? netTotalHeight - fallback * (layerCount - 1) : fallback));
  }

  const scaled = configuredHeights.map((heightValue) => Math.round((heightValue / configuredTotal) * netTotalHeight));
  const measuredTotal = scaled.reduce((sum, current) => sum + current, 0);
  if (scaled.length > 0 && measuredTotal !== netTotalHeight) {
    scaled[scaled.length - 1] += netTotalHeight - measuredTotal;
  }
  return scaled;
}

function buildDimensionLabel(
  mode: DimensionDisplayMode,
  outerName: string,
  outerValue: number,
  netName: string,
  netValue: number,
) {
  if (mode === 'outer') {
    return `${outerName} ${outerValue} mm`;
  }

  if (mode === 'net') {
    return `${netName} ${netValue} mm`;
  }

  return `${outerName} ${outerValue} mm / ${netName} ${netValue} mm`;
}

function normalizeConfig(config: Partial<Config> & Record<string, unknown>): Config {
  const columnLayersFromLegacy = Array.isArray(config.columnLayers)
    ? config.columnLayers
    : [config.leftLayers as number | undefined, config.rightLayers as number | undefined];

  const columnCount = clamp(
    Math.round(Number(config.columnCount ?? (Array.isArray(config.columnLayers) ? config.columnLayers.length : 2))),
    1,
    6,
  );
  const normalizedHeight = clamp(Math.round(Number(config.height ?? 2200)), 500, 3200);
  const normalizedWidth = clamp(Math.round(Number(config.width ?? 1200)), 400, 3000);
  const normalizedThickness = clamp(Math.round(Number(config.layerThickness ?? 30)), 10, 80);
  const normalizedLayers = normalizeColumnLayers(columnCount, columnLayersFromLegacy as number[]);
  const netTotalWidth = Math.max(columnCount * 60, normalizedWidth - (columnCount + 1) * normalizedThickness);

  return {
    width: normalizedWidth,
    height: normalizedHeight,
    depth: clamp(Math.round(Number(config.depth ?? 600)), 250, 1200),
    layerThickness: normalizedThickness,
    columnCount,
    columnNetWidths: normalizeColumnNetWidths(
      columnCount,
      config.columnNetWidths as number[] | undefined,
      Math.max(40, Math.round(netTotalWidth / columnCount)),
    ),
    columnLayers: normalizedLayers,
    columnLayerHeights: normalizeColumnLayerHeights(
      columnCount,
      normalizedLayers,
      config.columnLayerHeights as number[][] | undefined,
      normalizedHeight,
    ),
    doorSelections: normalizeDoorSelections(
      columnCount,
      normalizedLayers,
      (config.doorSelections as boolean[][] | undefined),
    ),
    shellPanels: normalizeShellPanels(config.shellPanels as Partial<ShellPanels> | undefined),
    partitionPanels: normalizePartitionPanels(columnCount, config.partitionPanels as boolean[] | undefined),
    shellPanelMaterials: normalizeShellPanelMaterials(config.shellPanelMaterials as Partial<ShellPanelMaterials> | undefined),
    partitionPanelMaterial: boardMaterials.includes(config.partitionPanelMaterial as BoardMaterial)
      ? (config.partitionPanelMaterial as BoardMaterial)
      : '镀锌钢板',
    boardMaterialCosts: normalizeBoardMaterialCosts(config.boardMaterialCosts as Partial<BoardMaterialCosts> | undefined),
    connectorMaterialCosts: normalizeConnectorMaterialCosts(config.connectorMaterialCosts as Partial<ConnectorMaterialCosts> | undefined),
    profileFinish: profileFinishes.includes(config.profileFinish as ProfileFinish) ? (config.profileFinish as ProfileFinish) : '银色阳极',
    connectorMaterial: connectorMaterials.includes(config.connectorMaterial as ConnectorMaterial) ? (config.connectorMaterial as ConnectorMaterial) : '铝合金',
    doorMaterial: doorMaterials.includes(config.doorMaterial as DoorMaterial) ? (config.doorMaterial as DoorMaterial) : '亚克力板',
  };
}

function normalizeSavedPlan(plan: unknown): SavedPlan | null {
  if (!plan || typeof plan !== 'object') {
    return null;
  }

  const source = plan as Partial<SavedPlan> & { config?: Partial<Config> & Record<string, unknown> };
  if (typeof source.id !== 'string' || typeof source.name !== 'string' || !source.config) {
    return null;
  }

  return {
    id: source.id,
    name: source.name,
    updatedAt: typeof source.updatedAt === 'string' ? source.updatedAt : new Date().toISOString(),
    config: normalizeConfig(source.config),
  };
}

function createPlanId() {
  if (typeof crypto !== 'undefined' && 'randomUUID' in crypto) {
    return crypto.randomUUID();
  }

  return `plan-${Date.now()}`;
}

function getStoragePlans() {
  if (typeof window === 'undefined') {
    return [] as SavedPlan[];
  }

  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      return [] as SavedPlan[];
    }

    const parsed = JSON.parse(raw) as unknown[];
    if (!Array.isArray(parsed)) {
      return [] as SavedPlan[];
    }

    return parsed.map(normalizeSavedPlan).filter((plan): plan is SavedPlan => plan !== null);
  } catch {
    return [] as SavedPlan[];
  }
}

function buildPlanName(config: Config) {
  return `${config.columnCount}列-${config.width}×${config.height}×${config.depth} 方案`;
}

function buildMaterialList(
  config: Config,
  profileLength: number,
  connectorCount: number,
  doorArea: number,
  doorPanelCount: number,
  shellPanelArea: number,
  shellPanelCount: number,
  partitionPanelArea: number,
  partitionPanelCount: number,
  boardMaterialLines: Array<{ material: BoardMaterial; area: number; count: number; note: string }>,
): MaterialLine[] {
  const frontFrameLength = config.width * 2 + config.height * 2;
  const rearFrameLength = config.width * 2 + config.height * 2;
  const depthRailsLength = config.depth * 4;
  const columnNetWidths = config.columnNetWidths;
  const dividerCount = config.columnLayers.reduce((sum, layers) => sum + Math.max(0, layers - 1), 0);
  const shelfRailsLength = config.columnLayers.reduce((sum, layers, columnIndex) => {
    const columnWidth = columnNetWidths[columnIndex] ?? 0;
    return sum + Math.max(0, layers - 1) * columnWidth * 0.72;
  }, 0);
  const partitionRailsLength = Math.max(0, config.columnCount - 1) * config.height * 2;

  const rows: MaterialLine[] = [
    {
      name: '前框主型材',
      spec: `${config.width} mm / ${config.height} mm`,
      quantity: 4,
      unit: '根',
      total: `${formatNumber(frontFrameLength)} mm`,
      note: '前面框四边切料',
    },
    {
      name: '后框主型材',
      spec: `${config.width} mm / ${config.height} mm`,
      quantity: 4,
      unit: '根',
      total: `${formatNumber(rearFrameLength)} mm`,
      note: '后面框四边切料',
    },
    {
      name: '深度连接型材',
      spec: `${config.depth} mm`,
      quantity: 4,
      unit: '根',
      total: `${formatNumber(depthRailsLength)} mm`,
      note: '上下左右深度方向连接',
    },
    {
      name: '列内层板支撑型材',
      spec: '按各列净宽 × 0.72',
      quantity: dividerCount * 2,
      unit: '根',
      total: `${formatNumber(shelfRailsLength)} mm`,
      note: '按每列内部层数估算',
    },
    {
      name: '列间竖向分隔型材',
      spec: `${config.height} mm`,
      quantity: Math.max(0, config.columnCount - 1) * 2,
      unit: '根',
      total: `${formatNumber(partitionRailsLength)} mm`,
      note: '列与列之间的分隔用料',
    },
    {
      name: '连接件',
      spec: config.connectorMaterial,
      quantity: connectorCount,
      unit: '个',
      total: `${connectorCount} 个`,
      note: '按角码和加固件估算',
    },
    {
      name: '柜门/面板',
      spec: config.doorMaterial,
      quantity: config.doorMaterial === '无柜门' ? 0 : doorPanelCount,
      unit: '扇',
      total: config.doorMaterial === '无柜门' ? '0' : `${doorArea.toFixed(2)} ㎡`,
      note: config.doorMaterial === '无柜门' ? '无需门板' : '按勾选格子门板估算',
    },
    {
      name: '外框板材',
      spec: '左/右/顶/底/后',
      quantity: shellPanelCount,
      unit: '块',
      total: `${shellPanelArea.toFixed(2)} ㎡`,
      note: '按勾选外板自动汇总',
    },
    {
      name: '列间隔板',
      spec: `${config.height} × ${config.depth} mm`,
      quantity: partitionPanelCount,
      unit: '块',
      total: `${partitionPanelArea.toFixed(2)} ㎡`,
      note: '按列间隔板勾选汇总',
    },
    {
      name: '型材总长',
      spec: config.profileFinish,
      quantity: 1,
      unit: '项',
      total: `${formatNumber(profileLength)} mm`,
      note: '用于采购参考',
    },
    {
      name: '层板型材厚度',
      spec: `${config.layerThickness} mm`,
      quantity: 1,
      unit: '项',
      total: `${config.layerThickness} mm`,
      note: '用于层间高度与结构计算',
    },
  ];

  boardMaterialLines.forEach((line, index) => {
    rows.push({
      name: index === 0 ? '板材分材质' : '板材分材质（续）',
      spec: `${line.material}（¥ ${config.boardMaterialCosts[line.material]}/㎡）`,
      quantity: line.count,
      unit: '块',
      total: `${line.area.toFixed(2)} ㎡`,
      note: line.note,
    });
  });

  return rows;
}

export default function App() {
  const svgRef = useRef<SVGSVGElement | null>(null);
  const [width, setWidth] = useState(1200);
  const [height, setHeight] = useState(2200);
  const [depth, setDepth] = useState(600);
  const [layerThickness, setLayerThickness] = useState(30);
  const [columnCount, setColumnCount] = useState(2);
  const [columnNetWidths, setColumnNetWidths] = useState<number[]>([555, 555]);
  const [columnNetWidthDrafts, setColumnNetWidthDrafts] = useState<string[]>(['555', '555']);
  const [editingColumnWidthIndex, setEditingColumnWidthIndex] = useState<number | null>(null);
  const [columnLayers, setColumnLayers] = useState<number[]>([4, 1]);
  const [columnLayerHeights, setColumnLayerHeights] = useState<number[][]>([[550, 550, 550, 550], [2200]]);
  const [doorSelections, setDoorSelections] = useState<boolean[][]>([[true, true, true, true], [true]]);
  const [shellPanels, setShellPanels] = useState<ShellPanels>({ left: true, right: true, top: true, bottom: true, back: true });
  const [partitionPanels, setPartitionPanels] = useState<boolean[]>([true]);
  const [shellPanelMaterials, setShellPanelMaterials] = useState<ShellPanelMaterials>({
    left: '镀锌钢板',
    right: '镀锌钢板',
    top: '铝塑板',
    bottom: '镀锌钢板',
    back: '木纹板',
  });
  const [partitionPanelMaterial, setPartitionPanelMaterial] = useState<BoardMaterial>('镀锌钢板');
  const [boardMaterialCosts, setBoardMaterialCosts] = useState<BoardMaterialCosts>({ ...boardPanelCostMap });
  const [connectorMaterialCosts, setConnectorMaterialCosts] = useState<ConnectorMaterialCosts>({ ...connectorCostMap });
  const [profileFinish, setProfileFinish] = useState<ProfileFinish>('银色阳极');
  const [connectorMaterial, setConnectorMaterial] = useState<ConnectorMaterial>('铝合金');
  const [doorMaterial, setDoorMaterial] = useState<DoorMaterial>('亚克力板');
  const [dimensionDisplayMode, setDimensionDisplayMode] = useState<DimensionDisplayMode>('both');
  const [sectionCollapsed, setSectionCollapsed] = useState<Record<ConfigSectionKey, boolean>>({
    size: false,
    structure: false,
    layer: true,
    door: true,
    panel: true,
    material: true,
  });
  const [planName, setPlanName] = useState('');
  const [savedPlans, setSavedPlans] = useState<SavedPlan[]>(() => getStoragePlans());
  const [selectedPlanId, setSelectedPlanId] = useState('');
  const [dragResizeState, setDragResizeState] = useState<DragResizeState | null>(null);
  const [dragDividerState, setDragDividerState] = useState<DragDividerState | null>(null);
  const [dragHintState, setDragHintState] = useState<DragHintState | null>(null);

  useEffect(() => {
    if (typeof window === 'undefined') {
      return;
    }

    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(savedPlans));
  }, [savedPlans]);

  const safeColumnCount = clamp(Math.round(columnCount), 1, 6);
  const safeColumnLayers = useMemo(() => normalizeColumnLayers(safeColumnCount, columnLayers), [safeColumnCount, columnLayers]);
  const safeLayerThickness = clamp(Math.round(layerThickness), 10, 80);
  const safeColumnLayerHeights = useMemo(
    () => normalizeColumnLayerHeights(safeColumnCount, safeColumnLayers, columnLayerHeights, clamp(height, 500, 3200)),
    [columnLayerHeights, height, safeColumnCount, safeColumnLayers],
  );
  const safeDoorSelections = useMemo(() => normalizeDoorSelections(safeColumnCount, safeColumnLayers, doorSelections), [doorSelections, safeColumnCount, safeColumnLayers]);
  const safeShellPanels = useMemo(() => normalizeShellPanels(shellPanels), [shellPanels]);
  const safePartitionPanels = useMemo(() => normalizePartitionPanels(safeColumnCount, partitionPanels), [partitionPanels, safeColumnCount]);
  const safeShellPanelMaterials = useMemo(() => normalizeShellPanelMaterials(shellPanelMaterials), [shellPanelMaterials]);
  const safePartitionPanelMaterial = useMemo(
    () => (boardMaterials.includes(partitionPanelMaterial) ? partitionPanelMaterial : '镀锌钢板'),
    [partitionPanelMaterial],
  );
  const safeBoardMaterialCosts = useMemo(() => normalizeBoardMaterialCosts(boardMaterialCosts), [boardMaterialCosts]);
  const safeConnectorMaterialCosts = useMemo(() => normalizeConnectorMaterialCosts(connectorMaterialCosts), [connectorMaterialCosts]);

  const config = useMemo<Config>(
    () => ({
      width,
      height,
      depth,
      layerThickness: safeLayerThickness,
      columnCount: safeColumnCount,
      columnNetWidths: safeColumnCount === 2
        ? normalizeLinkedTwoColumnWidths(
          columnNetWidths,
          Math.max(safeColumnCount * 60, clamp(width, 400, 3000) - (safeColumnCount + 1) * safeLayerThickness),
          Math.max(40, Math.round((Math.max(safeColumnCount * 60, clamp(width, 400, 3000) - (safeColumnCount + 1) * safeLayerThickness)) / safeColumnCount)),
        )
        : normalizeColumnNetWidths(
          safeColumnCount,
          columnNetWidths,
          Math.max(40, Math.round((Math.max(safeColumnCount * 60, clamp(width, 400, 3000) - (safeColumnCount + 1) * safeLayerThickness)) / safeColumnCount)),
        ),
      columnLayers: safeColumnLayers,
      columnLayerHeights: safeColumnLayerHeights,
      doorSelections: safeDoorSelections,
      shellPanels: safeShellPanels,
      partitionPanels: safePartitionPanels,
      shellPanelMaterials: safeShellPanelMaterials,
      partitionPanelMaterial: safePartitionPanelMaterial,
      boardMaterialCosts: safeBoardMaterialCosts,
      connectorMaterialCosts: safeConnectorMaterialCosts,
      profileFinish,
      connectorMaterial,
      doorMaterial,
    }),
    [
      connectorMaterial,
      safeConnectorMaterialCosts,
      depth,
      doorMaterial,
      height,
      profileFinish,
      safeColumnCount,
      safeColumnLayerHeights,
      safeColumnLayers,
      safeDoorSelections,
      safeBoardMaterialCosts,
      safeConnectorMaterialCosts,
      safePartitionPanelMaterial,
      safePartitionPanels,
      safeShellPanelMaterials,
      safeShellPanels,
      safeLayerThickness,
      columnNetWidths,
      width,
    ],
  );

  const safeWidth = clamp(width, 400, 3000);
  const safeHeight = clamp(height, 500, 3200);
  const safeDepth = clamp(depth, 250, 1200);
  const theoreticalNetWidth = Math.max(safeColumnCount * 60, safeWidth - (safeColumnCount + 1) * safeLayerThickness);
  const totalLayerCount = safeColumnLayers.reduce((sum, layers) => sum + layers, 0);
  const dividerCount = safeColumnLayers.reduce((sum, layers) => sum + Math.max(0, layers - 1), 0);
  const selectedDoorPanelCount = safeDoorSelections.reduce((sum, column) => sum + column.filter(Boolean).length, 0);
  const netColumnWidthMmList = useMemo(
    () => (safeColumnCount === 2
      ? normalizeLinkedTwoColumnWidths(columnNetWidths, theoreticalNetWidth, Math.max(40, Math.round(theoreticalNetWidth / safeColumnCount)))
      : normalizeColumnNetWidths(safeColumnCount, columnNetWidths, Math.max(40, Math.round(theoreticalNetWidth / safeColumnCount)))),
    [columnNetWidths, safeColumnCount, theoreticalNetWidth],
  );
  const netOverallWidth = Math.max(40 * safeColumnCount, netColumnWidthMmList.reduce((sum, current) => sum + current, 0));
  const previewCanvasMinWidth = Math.max(760, 220 + safeColumnCount * 120);
  const netColumnLayerHeightsMmList = useMemo(
    () => safeColumnLayers.map((layerCount, columnIndex) => {
      const configuredHeights = safeColumnLayerHeights[columnIndex] ?? [];
      return buildNetLayerHeightList(safeHeight, layerCount, safeLayerThickness, configuredHeights);
    }),
    [safeColumnLayerHeights, safeColumnLayers, safeHeight, safeLayerThickness],
  );
  const netOverallHeight = Math.max(120, safeHeight - safeLayerThickness * 2);
  const netOverallDepth = Math.max(80, safeDepth - safeLayerThickness * 2);

  useEffect(() => {
    if (editingColumnWidthIndex !== null) {
      return;
    }

    setColumnNetWidthDrafts(netColumnWidthMmList.map((value) => String(value)));
  }, [editingColumnWidthIndex, netColumnWidthMmList]);
  const shellPanelCount = useMemo(() => Object.values(safeShellPanels).filter(Boolean).length, [safeShellPanels]);
  const partitionPanelCount = useMemo(() => safePartitionPanels.filter(Boolean).length, [safePartitionPanels]);
  const boardMaterialLines = useMemo(() => {
    const add = (
      bucket: Map<BoardMaterial, { area: number; count: number; notes: string[] }>,
      material: BoardMaterial,
      area: number,
      count: number,
      note: string,
    ) => {
      if (count <= 0 || area <= 0) {
        return;
      }
      const current = bucket.get(material) ?? { area: 0, count: 0, notes: [] };
      current.area += area;
      current.count += count;
      current.notes.push(note);
      bucket.set(material, current);
    };

    const bucket = new Map<BoardMaterial, { area: number; count: number; notes: string[] }>();
    const sideArea = (netOverallHeight * netOverallDepth) / 1000000;
    const topBottomArea = (netOverallWidth * netOverallDepth) / 1000000;
    const backArea = (netOverallWidth * netOverallHeight) / 1000000;
    const partitionAreaEach = (netOverallHeight * netOverallDepth) / 1000000;

    if (safeShellPanels.left) {
      add(bucket, safeShellPanelMaterials.left, sideArea, 1, '左侧板');
    }
    if (safeShellPanels.right) {
      add(bucket, safeShellPanelMaterials.right, sideArea, 1, '右侧板');
    }
    if (safeShellPanels.top) {
      add(bucket, safeShellPanelMaterials.top, topBottomArea, 1, '顶板');
    }
    if (safeShellPanels.bottom) {
      add(bucket, safeShellPanelMaterials.bottom, topBottomArea, 1, '底板');
    }
    if (safeShellPanels.back) {
      add(bucket, safeShellPanelMaterials.back, backArea, 1, '后板');
    }

    if (partitionPanelCount > 0) {
      add(
        bucket,
        safePartitionPanelMaterial,
        partitionAreaEach * partitionPanelCount,
        partitionPanelCount,
        `列间隔板×${partitionPanelCount}`,
      );
    }

    return Array.from(bucket.entries()).map(([material, item]) => ({
      material,
      area: Number(item.area.toFixed(2)),
      count: item.count,
      note: item.notes.join('、'),
    }));
  }, [
    netOverallDepth,
    netOverallHeight,
    netOverallWidth,
    partitionPanelCount,
    safePartitionPanelMaterial,
    safeShellPanelMaterials,
    safeShellPanels,
  ]);
  const widthDimensionLabel = buildDimensionLabel(dimensionDisplayMode, '宽度', safeWidth, '净宽', netOverallWidth);
  const depthDimensionLabel = buildDimensionLabel(dimensionDisplayMode, '深度', safeDepth, '净深', netOverallDepth);
  const heightDimensionLines = useMemo(() => {
    if (dimensionDisplayMode === 'outer') {
      return [`高度 ${safeHeight} mm`];
    }

    if (dimensionDisplayMode === 'net') {
      return [`净高 ${netOverallHeight} mm`];
    }

    return [`高度 ${safeHeight} mm`, `净高 ${netOverallHeight} mm`];
  }, [dimensionDisplayMode, netOverallHeight, safeHeight]);
  const widthLabelBoxWidth = Math.max(170, Math.round(widthDimensionLabel.length * 8.2 + 28));
  const heightLabelMaxLineLength = heightDimensionLines.reduce((maxLength, line) => Math.max(maxLength, line.length), 0);
  const heightLabelBoxWidth = Math.max(98, Math.round(heightLabelMaxLineLength * 7.1 + 20));
  const heightLabelBoxHeight = heightDimensionLines.length === 2 ? 44 : 28;

  const stats = useMemo(() => {
    const shelfRailsLength = safeColumnLayers.reduce((sum, layers, columnIndex) => {
      const columnWidth = netColumnWidthMmList[columnIndex] ?? 0;
      return sum + Math.max(0, layers - 1) * columnWidth * 0.72;
    }, 0);
    const profileLength = safeWidth * 2 + safeHeight * 2 + safeDepth * 4 + shelfRailsLength + Math.max(0, safeColumnCount - 1) * safeHeight * 2;
    const connectorCount = 8 + dividerCount * 4 + Math.max(0, safeColumnCount - 1) * 4;
    const doorArea = doorMaterial === '无柜门'
      ? 0
      : safeDoorSelections.reduce((sum, column, columnIndex) => {
        const columnWidthMm = netColumnWidthMmList[columnIndex] ?? Math.round(safeWidth / safeColumnCount);
        const columnHeights = netColumnLayerHeightsMmList[columnIndex] ?? [];
        const columnArea = column.reduce((columnSum, enabled, rowIndex) => {
          if (!enabled) {
            return columnSum;
          }

          return columnSum + columnWidthMm * (columnHeights[rowIndex] ?? 0);
        }, 0);
        return sum + columnArea;
      }, 0) / 1000000;
    const shellPanelArea = Number(
      (
        (safeShellPanels.left ? netOverallHeight * netOverallDepth : 0)
        + (safeShellPanels.right ? netOverallHeight * netOverallDepth : 0)
        + (safeShellPanels.top ? netOverallWidth * netOverallDepth : 0)
        + (safeShellPanels.bottom ? netOverallWidth * netOverallDepth : 0)
        + (safeShellPanels.back ? netOverallWidth * netOverallHeight : 0)
      / 1000000
      ).toFixed(2),
    );
    const partitionPanelArea = Number(((partitionPanelCount * netOverallHeight * netOverallDepth) / 1000000).toFixed(2));
    const boardPanelCost = boardMaterialLines.reduce((sum, line) => sum + line.area * safeBoardMaterialCosts[line.material], 0);
    const materialCost = Math.round(
      profileLength / 1000 * 82
      + connectorCount * safeConnectorMaterialCosts[connectorMaterial]
      + doorArea * (doorMaterial === '无柜门' ? 0 : doorCostMap[doorMaterial])
      + boardPanelCost,
    );

    return {
      profileLength,
      connectorCount,
      doorArea,
      shellPanelArea,
      partitionPanelArea,
      materialCost,
    };
  }, [
    connectorMaterial,
    dividerCount,
    doorMaterial,
    netOverallDepth,
    netOverallHeight,
    netOverallWidth,
    boardMaterialLines,
    partitionPanelCount,
    safeColumnCount,
    safeColumnLayers,
    safeDepth,
    safeDoorSelections,
    safeHeight,
    safeBoardMaterialCosts,
    safeConnectorMaterialCosts,
    safeShellPanels,
    netColumnLayerHeightsMmList,
    netColumnWidthMmList,
    safeWidth,
  ]);

  const materialList = useMemo(
    () => buildMaterialList(
      config,
      stats.profileLength,
      stats.connectorCount,
      stats.doorArea,
      doorMaterial === '无柜门' ? 0 : selectedDoorPanelCount,
      stats.shellPanelArea,
      shellPanelCount,
      stats.partitionPanelArea,
      partitionPanelCount,
      boardMaterialLines,
    ),
    [
      boardMaterialLines,
      config,
      doorMaterial,
      partitionPanelCount,
      selectedDoorPanelCount,
      shellPanelCount,
      stats.connectorCount,
      stats.doorArea,
      stats.partitionPanelArea,
      stats.profileLength,
      stats.shellPanelArea,
    ],
  );

  const preview = useMemo(() => {
    const viewWidth = 760;
    const viewHeight = 520;
    const frameX = 136;
    const frameY = 116;
    const frameWidth = 448;
    const frameHeight = 270;
    const depthOffset = 38 + ((safeDepth - 250) / (1200 - 250)) * (88 - 38);
    const totalNetWidth = netColumnWidthMmList.reduce((sum, current) => sum + current, 0) || 1;
    const columnWidths = netColumnWidthMmList.map((columnNetWidth, index) => {
      if (index === netColumnWidthMmList.length - 1) {
        const consumed = netColumnWidthMmList.slice(0, -1).reduce((sum, item) => sum + (frameWidth * item) / totalNetWidth, 0);
        return frameWidth - consumed;
      }
      return (frameWidth * columnNetWidth) / totalNetWidth;
    });
    const columnPositions = columnWidths.reduce<number[]>((positions, columnWidth, index) => {
      positions.push(index === 0 ? frameX : positions[index - 1] + columnWidths[index - 1]);
      return positions;
    }, []);
    const depthX = frameX + depthOffset;
    const depthY = frameY - depthOffset * 0.68;
    const depthHandleX = depthX - 36;
    const depthHandleY = depthY + 8;
    const shelfThickness = clamp(safeLayerThickness / 5, 2, 9);
    const frameTint = profileFinish === '黑色喷粉' ? '#2d323a' : profileFinish === '香槟金' ? '#9f8a58' : '#c4cad4';
    const doorFill = doorMaterial === '无柜门'
      ? 'transparent'
      : doorMaterial === '亚克力板'
        ? 'rgba(176, 214, 236, 0.2)'
        : doorMaterial === '钢化玻璃'
          ? 'rgba(154, 196, 228, 0.13)'
          : 'rgba(176, 144, 116, 0.25)';
    const doorStroke = doorMaterial === '无柜门' ? 'transparent' : 'rgba(230, 238, 246, 0.7)';
    const handleFill = doorMaterial === '无柜门' ? 'transparent' : 'rgba(40, 50, 65, 0.9)';

    return {
      viewWidth,
      viewHeight,
      frameX,
      frameY,
      frameWidth,
      frameHeight,
      depthOffset,
      depthX,
      depthY,
      depthHandleX,
      depthHandleY,
      columnWidths,
      columnPositions,
      safeColumnCount,
      safeColumnLayers,
      safeColumnLayerHeights,
      safeDoorSelections,
      shelfThickness,
      frameTint,
      doorFill,
      doorStroke,
      handleFill,
    };
  }, [
    doorMaterial,
    profileFinish,
    safeColumnCount,
    safeColumnLayerHeights,
    safeColumnLayers,
    safeDepth,
    safeDoorSelections,
    safeLayerThickness,
    netColumnWidthMmList,
  ]);

  const columnWidthMmList = netColumnWidthMmList;

  function savePlan() {
    const name = planName.trim() || buildPlanName(config);
    const nextPlan: SavedPlan = {
      id: selectedPlanId || createPlanId(),
      name,
      updatedAt: new Date().toISOString(),
      config,
    };

    setSavedPlans((currentPlans) => {
      const existingIndex = currentPlans.findIndex((plan) => plan.id === nextPlan.id);
      if (existingIndex === -1) {
        return [nextPlan, ...currentPlans];
      }

      const updated = [...currentPlans];
      updated[existingIndex] = nextPlan;
      return updated;
    });

    setSelectedPlanId(nextPlan.id);
    setPlanName(name);
  }

  function loadPlan(planId: string) {
    const plan = savedPlans.find((item) => item.id === planId);
    if (!plan) {
      return;
    }

    setWidth(plan.config.width);
    setHeight(plan.config.height);
    setDepth(plan.config.depth);
    setLayerThickness(plan.config.layerThickness);
    setColumnCount(plan.config.columnCount);
    setColumnNetWidths(plan.config.columnNetWidths);
    setColumnLayers(plan.config.columnLayers);
    setColumnLayerHeights(plan.config.columnLayerHeights);
    setDoorSelections(plan.config.doorSelections);
    setShellPanels(plan.config.shellPanels);
    setPartitionPanels(plan.config.partitionPanels);
    setShellPanelMaterials(plan.config.shellPanelMaterials);
    setPartitionPanelMaterial(plan.config.partitionPanelMaterial);
    setBoardMaterialCosts(plan.config.boardMaterialCosts);
    setConnectorMaterialCosts(plan.config.connectorMaterialCosts);
    setProfileFinish(plan.config.profileFinish);
    setConnectorMaterial(plan.config.connectorMaterial);
    setDoorMaterial(plan.config.doorMaterial);
    setSelectedPlanId(plan.id);
    setPlanName(plan.name);
  }

  function deletePlan(planId: string) {
    setSavedPlans((currentPlans) => currentPlans.filter((plan) => plan.id !== planId));
    if (selectedPlanId === planId) {
      setSelectedPlanId('');
      setPlanName('');
    }
  }

  function resetBoardMaterialCosts() {
    setBoardMaterialCosts({ ...boardPanelCostMap });
    setConnectorMaterialCosts({ ...connectorCostMap });
  }

  function resetBoardMaterialSelections() {
    setShellPanelMaterials({
      left: '镀锌钢板',
      right: '镀锌钢板',
      top: '铝塑板',
      bottom: '镀锌钢板',
      back: '木纹板',
    });
    setPartitionPanelMaterial('镀锌钢板');
  }

  function exportMaterialListToExcel() {
    const timestamp = new Date();
    const dateText = timestamp.toISOString().slice(0, 10);
    const planLabel = planName.trim() || buildPlanName(config);
    const rows = materialList.map((item) => ({
      项目: item.name,
      规格: item.spec,
      数量: item.quantity,
      单位: item.unit,
      合计: item.total,
      备注: item.note,
    }));

    const workbook = XLSX.utils.book_new();
    const summary = [
      ['方案名称', planLabel],
      ['外尺寸', `${safeWidth} × ${safeHeight} × ${safeDepth} mm`],
      ['型材总长度', `${formatNumber(stats.profileLength)} mm`],
      ['连接件数量', `${stats.connectorCount} 个`],
      ['柜门面积', `${stats.doorArea.toFixed(2)} ㎡`],
      ['预估成本', `¥ ${formatNumber(stats.materialCost)}`],
      ['导出时间', timestamp.toLocaleString('zh-CN')],
      [],
    ];
    const header = [['项目', '规格', '数量', '单位', '合计', '备注']];
    const body = rows.map((item) => [item.项目, item.规格, item.数量, item.单位, item.合计, item.备注]);
    const sheet = XLSX.utils.aoa_to_sheet([...summary, ...header, ...body]);

    sheet['!cols'] = [
      { wch: 20 },
      { wch: 28 },
      { wch: 10 },
      { wch: 10 },
      { wch: 20 },
      { wch: 34 },
    ];

    XLSX.utils.book_append_sheet(workbook, sheet, '材料清单');
    XLSX.writeFile(workbook, `材料清单-${safeWidth}x${safeHeight}x${safeDepth}-${dateText}.xlsx`);
  }

  function commitColumnWidthDraft(columnIndex: number) {
    const currentText = columnNetWidthDrafts[columnIndex] ?? '';
    const fallback = Math.max(40, Math.round(theoreticalNetWidth / safeColumnCount));
    const normalized = normalizeColumnNetWidths(safeColumnCount, columnNetWidths, fallback);
    const fallbackValue = normalized[columnIndex] ?? fallback;
    const parsed = Number(currentText);
    const nextValue = clamp(Math.round(Number.isFinite(parsed) ? parsed : fallbackValue), 40, 2600);

    setColumnNetWidths((currentWidths) => {
      const currentNormalized = normalizeColumnNetWidths(safeColumnCount, currentWidths, fallback);
      if (safeColumnCount === 2) {
        const pair = [...currentNormalized];
        pair[columnIndex] = nextValue;
        return normalizeLinkedTwoColumnWidths(pair, theoreticalNetWidth, fallback);
      }

      return currentNormalized.map((value, index) => (index === columnIndex ? nextValue : value));
    });
  }

  function toggleSection(section: ConfigSectionKey) {
    setSectionCollapsed((current) => ({
      ...current,
      [section]: !current[section],
    }));
  }

  function setAllSectionsCollapsed(collapsed: boolean) {
    setSectionCollapsed((current) => {
      const next = { ...current };
      configSections.forEach((sectionKey) => {
        next[sectionKey] = collapsed;
      });
      return next;
    });
  }

  const hasCollapsedSection = configSections.some((sectionKey) => sectionCollapsed[sectionKey]);
  const hasExpandedSection = configSections.some((sectionKey) => !sectionCollapsed[sectionKey]);

  const selectedPlan = savedPlans.find((plan) => plan.id === selectedPlanId);
  const previewCursor = dragResizeState?.type === 'width'
    ? 'ew-resize'
    : dragResizeState?.type === 'height'
      ? 'ns-resize'
      : dragResizeState?.type === 'depth'
        ? 'nesw-resize'
        : dragDividerState
          ? 'ew-resize'
        : 'default';

  function updateWidthWithColumnScale(nextWidthValue: number) {
    const nextWidth = clamp(Math.round(nextWidthValue), 400, 3000);
    setWidth(nextWidth);
    setColumnNetWidths((currentWidths) => {
      const nextTotal = Math.max(safeColumnCount * 60, nextWidth - (safeColumnCount + 1) * safeLayerThickness);
      const nextFallback = Math.max(40, Math.round(nextTotal / safeColumnCount));
      return scaleColumnNetWidths(currentWidths, safeColumnCount, nextTotal, nextFallback);
    });
  }

  function updateHeightValue(nextHeightValue: number) {
    setHeight(clamp(Math.round(nextHeightValue), 500, 3200));
  }

  function updateDepthValue(nextDepthValue: number) {
    setDepth(clamp(Math.round(nextDepthValue), 250, 1200));
  }

  function toDragStep(value: number, event: ReactPointerEvent<SVGElement>) {
    const step = event.shiftKey ? 5 : 10;
    return Math.round(value / step) * step;
  }

  function updateDragHint(pointX: number, pointY: number, label: string) {
    setDragHintState({
      x: clamp(pointX + 14, 24, preview.viewWidth - 24),
      y: clamp(pointY - 16, 24, preview.viewHeight - 24),
      label,
    });
  }

  function getSvgViewPoint(event: ReactPointerEvent<SVGElement>) {
    const svg = svgRef.current;
    if (!svg) {
      return null;
    }

    const rect = svg.getBoundingClientRect();
    if (!rect.width || !rect.height) {
      return null;
    }

    return {
      x: ((event.clientX - rect.left) / rect.width) * preview.viewWidth,
      y: ((event.clientY - rect.top) / rect.height) * preview.viewHeight,
    };
  }

  function depthFromPoint(pointX: number, pointY: number) {
    const minDepth = 250;
    const maxDepth = 1200;
    const minDepthOffset = 38;
    const maxDepthOffset = 88;
    const startX = preview.frameX - 10;
    const startY = preview.frameY - 8;
    const dirLength = Math.hypot(1, 0.68);
    const unitX = 1 / dirLength;
    const unitY = -0.68 / dirLength;
    const projectedOffset = (pointX - startX) * unitX + (pointY - startY) * unitY;
    const nextOffset = clamp(projectedOffset, minDepthOffset, maxDepthOffset);
    const ratio = (nextOffset - minDepthOffset) / (maxDepthOffset - minDepthOffset);
    return clamp(Math.round(minDepth + ratio * (maxDepth - minDepth)), minDepth, maxDepth);
  }

  function applyResizeFromPointer(type: ResizeHandleType, event: ReactPointerEvent<SVGElement>) {
    const point = getSvgViewPoint(event);
    if (!point) {
      return;
    }

    if (type === 'width') {
      const widthMmPerViewUnit = safeWidth / preview.frameWidth;
      const nextWidth = toDragStep((point.x - preview.frameX) * widthMmPerViewUnit, event);
      updateWidthWithColumnScale(nextWidth);
      updateDragHint(point.x, point.y, `宽度 ${clamp(Math.round(nextWidth), 400, 3000)} mm`);
      return;
    }

    if (type === 'height') {
      const heightMmPerViewUnit = safeHeight / preview.frameHeight;
      const nextHeight = toDragStep((point.y - preview.frameY) * heightMmPerViewUnit, event);
      updateHeightValue(nextHeight);
      updateDragHint(point.x, point.y, `高度 ${clamp(Math.round(nextHeight), 500, 3200)} mm`);
      return;
    }

    const nextDepth = toDragStep(depthFromPoint(point.x, point.y), event);
    updateDepthValue(nextDepth);
    updateDragHint(point.x, point.y, `深度 ${clamp(Math.round(nextDepth), 250, 1200)} mm`);
  }

  function startResizeDrag(type: ResizeHandleType, event: ReactPointerEvent<SVGElement>) {
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    setDragResizeState({ type, pointerId: event.pointerId });
    applyResizeFromPointer(type, event);
  }

  function moveResizeDrag(event: ReactPointerEvent<SVGElement>) {
    if (!dragResizeState || event.pointerId !== dragResizeState.pointerId) {
      return;
    }

    applyResizeFromPointer(dragResizeState.type, event);
  }

  function endResizeDrag(event: ReactPointerEvent<SVGElement>) {
    if (!dragResizeState || event.pointerId !== dragResizeState.pointerId) {
      return;
    }

    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    setDragResizeState(null);
    setDragHintState(null);
  }

  function applyDividerFromPointer(dividerIndex: number, event: ReactPointerEvent<SVGElement>) {
    const point = getSvgViewPoint(event);
    if (!point) {
      return;
    }

    const totalNet = netColumnWidthMmList.reduce((sum, current) => sum + current, 0);
    if (totalNet <= 0) {
      return;
    }

    const leftColumnIndex = dividerIndex;
    const rightColumnIndex = dividerIndex + 1;
    const leftValue = netColumnWidthMmList[leftColumnIndex] ?? 0;
    const rightValue = netColumnWidthMmList[rightColumnIndex] ?? 0;
    const pairTotal = leftValue + rightValue;
    if (pairTotal <= 80) {
      return;
    }

    const prefixBeforePair = netColumnWidthMmList
      .slice(0, leftColumnIndex)
      .reduce((sum, current) => sum + current, 0);

    const ratio = clamp((point.x - preview.frameX) / preview.frameWidth, 0, 1);
    const targetCumulative = Math.round(ratio * totalNet);
    const boundedCumulative = clamp(targetCumulative, prefixBeforePair + 40, prefixBeforePair + pairTotal - 40);
    const rawLeft = boundedCumulative - prefixBeforePair;
    const nextLeft = clamp(toDragStep(rawLeft, event), 40, pairTotal - 40);
    const nextRight = pairTotal - nextLeft;

    setColumnNetWidths((currentWidths) => {
      const fallback = Math.max(40, Math.round(theoreticalNetWidth / safeColumnCount));
      const normalized = safeColumnCount === 2
        ? normalizeLinkedTwoColumnWidths(currentWidths, theoreticalNetWidth, fallback)
        : normalizeColumnNetWidths(safeColumnCount, currentWidths, fallback);

      return normalized.map((value, index) => {
        if (index === leftColumnIndex) {
          return nextLeft;
        }
        if (index === rightColumnIndex) {
          return nextRight;
        }
        return value;
      });
    });

    updateDragHint(point.x, point.y, `列宽 ${nextLeft} mm | ${nextRight} mm`);
  }

  function startDividerDrag(dividerIndex: number, event: ReactPointerEvent<SVGElement>) {
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    setDragDividerState({ dividerIndex, pointerId: event.pointerId });
    applyDividerFromPointer(dividerIndex, event);
  }

  function moveDividerDrag(event: ReactPointerEvent<SVGElement>) {
    if (!dragDividerState || event.pointerId !== dragDividerState.pointerId) {
      return;
    }

    applyDividerFromPointer(dragDividerState.dividerIndex, event);
  }

  function endDividerDrag(event: ReactPointerEvent<SVGElement>) {
    if (!dragDividerState || event.pointerId !== dragDividerState.pointerId) {
      return;
    }

    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    setDragDividerState(null);
    setDragHintState(null);
  }

  return (
    <div className="app-shell">
      <div className="ambient ambient-a" />
      <div className="ambient ambient-b" />

      <main className="layout">
        <section className="hero-card">
          <div className="hero-copy">
            <p className="eyebrow">Aluminum Frame Studio</p>
            <h1>铝型材框架设计器</h1>
            <p className="lede">
              自定义长、宽、高、深度、分层、连接件和柜门材质，实时预览结构外观，自动列出采购清单，并把方案保存在浏览器里方便后续修改。
            </p>
          </div>
          <div className="hero-plan">
            <div className="hero-plan-card">
              <div className="panel-heading compact">
                <div>
                  <h2>方案保存</h2>
                </div>
              </div>

              <div className="plan-quick-body">
                <div className="plan-quick-grid">
                  <div className="plan-quick-column">
                    <label>
                      方案名称
                      <input value={planName} onChange={(event) => setPlanName(event.target.value)} placeholder={buildPlanName(config)} />
                    </label>
                    <div className="action-row">
                      <button type="button" className="primary-button" onClick={savePlan}>
                        保存当前方案
                      </button>
                    </div>
                  </div>

                  <div className="plan-quick-column">
                    <label>
                      已保存方案
                      <select value={selectedPlanId} onChange={(event) => setSelectedPlanId(event.target.value)}>
                        <option value="">请选择方案</option>
                        {savedPlans.map((plan) => (
                          <option key={plan.id} value={plan.id}>
                            {plan.name} · {new Date(plan.updatedAt).toLocaleString('zh-CN')}
                          </option>
                        ))}
                      </select>
                    </label>
                    <div className="action-row action-row-split">
                      <button type="button" onClick={() => loadPlan(selectedPlanId)} disabled={!selectedPlanId}>
                        载入方案
                      </button>
                      <button type="button" className="ghost-button" onClick={() => deletePlan(selectedPlanId)} disabled={!selectedPlanId}>
                        删除方案
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </section>

        <section className="workspace">
          <aside className="panel controls">
            <div className="controls-header">
              <h2>参数配置</h2>
              <div className="controls-actions">
                <button type="button" className="ghost-button" onClick={() => setAllSectionsCollapsed(false)} disabled={!hasCollapsedSection}>
                  全部展开
                </button>
                <button type="button" className="ghost-button" onClick={() => setAllSectionsCollapsed(true)} disabled={!hasExpandedSection}>
                  全部收起
                </button>
              </div>
            </div>

            <fieldset>
              <legend>
                <button type="button" className="legend-toggle-btn" onClick={() => toggleSection('size')}>
                  <span className="legend-toggle-title">尺寸</span>
                  <span className="legend-toggle-icon" aria-hidden="true">{sectionCollapsed.size ? '▸' : '▾'}</span>
                </button>
              </legend>
              {!sectionCollapsed.size && (
                <>
                  <label>
                    长度 / 宽度（mm）
                    <input
                      type="number"
                      min={400}
                      max={3000}
                      value={width}
                      onChange={(event) => updateWidthWithColumnScale(numberFromString(event.target.value, width))}
                    />
                  </label>
                  <label>
                    高度（mm）
                    <input type="number" min={500} max={3200} value={height} onChange={(event) => updateHeightValue(numberFromString(event.target.value, height))} />
                  </label>
                  <label>
                    深度（mm）
                    <input type="number" min={250} max={1200} value={depth} onChange={(event) => updateDepthValue(numberFromString(event.target.value, depth))} />
                  </label>
                  <label>
                    预览尺寸标注
                    <select value={dimensionDisplayMode} onChange={(event) => setDimensionDisplayMode(event.target.value as DimensionDisplayMode)}>
                      <option value="outer">仅外尺寸</option>
                      <option value="net">仅净尺寸</option>
                      <option value="both">外尺寸 + 净尺寸</option>
                    </select>
                  </label>
                </>
              )}
            </fieldset>

            <fieldset>
              <legend>
                <button type="button" className="legend-toggle-btn" onClick={() => toggleSection('structure')}>
                  <span className="legend-toggle-title">结构</span>
                  <span className="legend-toggle-icon" aria-hidden="true">{sectionCollapsed.structure ? '▸' : '▾'}</span>
                </button>
              </legend>
              {!sectionCollapsed.structure && (
                <>
              <label>
                列数
                <input
                  type="range"
                  min={1}
                  max={6}
                  value={columnCount}
                  onChange={(event) => {
                    const nextCount = clamp(Math.round(numberFromString(event.target.value, columnCount)), 1, 6);
                    const nextTotal = Math.max(nextCount * 60, safeWidth - (nextCount + 1) * safeLayerThickness);
                    const nextFallback = Math.max(40, Math.round(nextTotal / nextCount));
                    setColumnCount(nextCount);
                    setColumnNetWidths((currentWidths) => {
                      return nextCount === 2
                        ? normalizeLinkedTwoColumnWidths(currentWidths, nextTotal, nextFallback)
                        : scaleColumnNetWidths(currentWidths, nextCount, nextTotal, nextFallback);
                    });
                    setColumnLayers((currentLayers) => {
                      const nextLayers = currentLayers.slice(0, nextCount);
                      while (nextLayers.length < nextCount) {
                        nextLayers.push(1);
                      }
                      return nextLayers;
                    });
                    setDoorSelections((currentSelections) => {
                      const nextSelections = currentSelections.slice(0, nextCount);
                      while (nextSelections.length < nextCount) {
                        nextSelections.push([true]);
                      }
                      return nextSelections;
                    });
                    setColumnLayerHeights((currentHeights) => {
                      const nextHeights = currentHeights.slice(0, nextCount);
                      while (nextHeights.length < nextCount) {
                        nextHeights.push([safeHeight]);
                      }
                      return nextHeights;
                    });
                    setPartitionPanels((currentPanels) => {
                      const nextDividerCount = Math.max(0, nextCount - 1);
                      const nextPanels = currentPanels.slice(0, nextDividerCount);
                      while (nextPanels.length < nextDividerCount) {
                        nextPanels.push(true);
                      }
                      return nextPanels;
                    });
                  }}
                />
                <span>{safeColumnCount} 列</span>
              </label>

              <div className="column-list">
                {safeColumnLayers.map((layers, index) => (
                  <label key={index}>
                    第 {index + 1} 列层数
                    <input
                      type="range"
                      min={1}
                      max={8}
                      value={layers}
                      onChange={(event) => {
                        const nextValue = clamp(Math.round(numberFromString(event.target.value, layers)), 1, 8);
                        setColumnLayers((currentLayers) => currentLayers.map((item, itemIndex) => (itemIndex === index ? nextValue : item)));
                        setDoorSelections((currentSelections) => {
                          const currentColumn = currentSelections[index] ?? [];
                          const nextColumn = currentColumn.slice(0, nextValue);
                          while (nextColumn.length < nextValue) {
                            nextColumn.push(true);
                          }

                          return currentSelections.map((column, columnIndex) => (columnIndex === index ? nextColumn : column));
                        });
                        setColumnLayerHeights((currentHeights) => {
                          const currentColumnHeights = currentHeights[index] ?? [];
                          const nextColumnHeights = currentColumnHeights.slice(0, nextValue);
                          while (nextColumnHeights.length < nextValue) {
                            nextColumnHeights.push(Math.max(80, Math.round(safeHeight / nextValue)));
                          }
                          return currentHeights.map((column, columnIndex) => (columnIndex === index ? nextColumnHeights : column));
                        });
                      }}
                    />
                    <span>{layers} 层</span>
                  </label>
                ))}

                {netColumnWidthMmList.map((columnWidth, columnIndex) => (
                  <label key={`column-width-${columnIndex}`}>
                    第 {columnIndex + 1} 列净宽（mm）
                    <input
                      type="number"
                      min={40}
                      max={2600}
                      value={columnNetWidthDrafts[columnIndex] ?? String(columnWidth)}
                      onFocus={() => setEditingColumnWidthIndex(columnIndex)}
                      onChange={(event) => {
                        const nextText = event.target.value;
                        setColumnNetWidthDrafts((currentDrafts) =>
                          currentDrafts.map((item, index) => (index === columnIndex ? nextText : item)),
                        );
                      }}
                      onBlur={() => {
                        commitColumnWidthDraft(columnIndex);
                        setEditingColumnWidthIndex(null);
                      }}
                      onKeyDown={(event) => {
                        if (event.key === 'Enter') {
                          event.currentTarget.blur();
                        }
                      }}
                    />
                  </label>
                ))}
                <p className="hint-text">2 列时净宽联动并自动保持总净宽 {theoreticalNetWidth} mm；多列时按输入值生效（当前总净宽 {netOverallWidth} mm）。</p>
              </div>
                </>
              )}
            </fieldset>

            <fieldset>
              <legend>
                <button type="button" className="legend-toggle-btn" onClick={() => toggleSection('layer')}>
                  <span className="legend-toggle-title">层高与型材厚度</span>
                  <span className="legend-toggle-icon" aria-hidden="true">{sectionCollapsed.layer ? '▸' : '▾'}</span>
                </button>
              </legend>
              {!sectionCollapsed.layer && (
                <>
              <label>
                层板型材厚度（mm）
                <input
                  type="number"
                  min={10}
                  max={80}
                  value={layerThickness}
                  onChange={(event) => setLayerThickness(numberFromString(event.target.value, layerThickness))}
                />
              </label>
              <p className="hint-text">净尺寸按外尺寸扣除型材厚度计算：列宽扣除（列数+1）根，层高扣除（层数+1）根。</p>

              {safeColumnLayers.map((layers, columnIndex) => (
                <div key={`height-col-${columnIndex}`} className="height-column-group">
                  <p>第 {columnIndex + 1} 列层高（mm）</p>
                  <div className="height-grid">
                    {Array.from({ length: layers }, (_, rowIndex) => {
                      const value = safeColumnLayerHeights[columnIndex]?.[rowIndex] ?? Math.round(safeHeight / layers);
                      return (
                        <label key={`height-cell-${columnIndex}-${rowIndex}`} className="height-item">
                          第 {rowIndex + 1} 层
                          <input
                            type="number"
                            min={80}
                            max={2800}
                            value={value}
                            onChange={(event) => {
                              const nextValue = clamp(Math.round(numberFromString(event.target.value, value)), 80, 2800);
                              setColumnLayerHeights((currentHeights) => {
                                const normalized = normalizeColumnLayerHeights(safeColumnCount, safeColumnLayers, currentHeights, safeHeight);
                                return normalized.map((column, targetColumnIndex) =>
                                  targetColumnIndex === columnIndex
                                    ? column.map((heightValue, targetRowIndex) => (targetRowIndex === rowIndex ? nextValue : heightValue))
                                    : column,
                                );
                              });
                            }}
                          />
                        </label>
                      );
                    })}
                  </div>
                </div>
              ))}
                </>
              )}
            </fieldset>

            <fieldset>
              <legend>
                <button type="button" className="legend-toggle-btn" onClick={() => toggleSection('door')}>
                  <span className="legend-toggle-title">门板开关</span>
                  <span className="legend-toggle-icon" aria-hidden="true">{sectionCollapsed.door ? '▸' : '▾'}</span>
                </button>
              </legend>
              {!sectionCollapsed.door && (
                <>
              {safeColumnLayers.map((layers, columnIndex) => (
                <div key={`door-col-${columnIndex}`} className="door-column-group">
                  <p>第 {columnIndex + 1} 列</p>
                  <div className="door-toggle-grid">
                    {Array.from({ length: layers }, (_, rowIndex) => {
                      const checked = safeDoorSelections[columnIndex]?.[rowIndex] ?? true;
                      return (
                        <label key={`door-cell-${columnIndex}-${rowIndex}`} className="door-toggle-item">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={(event) => {
                              const nextChecked = event.target.checked;
                              setDoorSelections((currentSelections) => {
                                const normalized = normalizeDoorSelections(safeColumnCount, safeColumnLayers, currentSelections);
                                return normalized.map((column, targetColumnIndex) =>
                                  targetColumnIndex === columnIndex
                                    ? column.map((item, targetRowIndex) => (targetRowIndex === rowIndex ? nextChecked : item))
                                    : column,
                                );
                              });
                            }}
                          />
                          第 {rowIndex + 1} 层
                        </label>
                      );
                    })}
                  </div>
                </div>
              ))}
              <p className="hint-text">勾选表示该格子安装门板。</p>
                </>
              )}
            </fieldset>

            <fieldset>
              <legend>
                <button type="button" className="legend-toggle-btn" onClick={() => toggleSection('panel')}>
                  <span className="legend-toggle-title">结构板材</span>
                  <span className="legend-toggle-icon" aria-hidden="true">{sectionCollapsed.panel ? '▸' : '▾'}</span>
                </button>
              </legend>
              {!sectionCollapsed.panel && (
                <>
              <div className="door-column-group">
                <p>外框板材（独立勾选）</p>
                <div className="door-toggle-grid">
                  {([
                    ['left', '左侧板'],
                    ['right', '右侧板'],
                    ['top', '顶板'],
                    ['bottom', '底板'],
                    ['back', '后板'],
                  ] as const).map(([key, label]) => (
                    <div key={key} className="panel-toggle-item">
                      <label className="door-toggle-item">
                        <input
                          type="checkbox"
                          checked={safeShellPanels[key]}
                          onChange={(event) => {
                            const nextChecked = event.target.checked;
                            setShellPanels((currentPanels) => ({
                              ...currentPanels,
                              [key]: nextChecked,
                            }));
                          }}
                        />
                        {label}
                      </label>
                      <select
                        value={safeShellPanelMaterials[key]}
                        onChange={(event) => {
                          const nextMaterial = event.target.value as BoardMaterial;
                          setShellPanelMaterials((currentMaterials) => ({
                            ...currentMaterials,
                            [key]: nextMaterial,
                          }));
                        }}
                      >
                        {boardMaterials.map((materialOption) => (
                          <option key={materialOption} value={materialOption}>{materialOption}</option>
                        ))}
                      </select>
                    </div>
                  ))}
                </div>
              </div>

              {safeColumnCount > 1 && (
                <div className="door-column-group">
                  <p>列间隔板（独立勾选）</p>
                  <div className="door-toggle-grid">
                    {safePartitionPanels.map((enabled, dividerIndex) => (
                      <label key={`partition-${dividerIndex}`} className="door-toggle-item">
                        <input
                          type="checkbox"
                          checked={enabled}
                          onChange={(event) => {
                            const nextChecked = event.target.checked;
                            setPartitionPanels((currentPanels) =>
                              normalizePartitionPanels(safeColumnCount, currentPanels).map((item, index) => (index === dividerIndex ? nextChecked : item)),
                            );
                          }}
                        />
                        第 {dividerIndex + 1} 道隔板
                      </label>
                    ))}
                  </div>
                  <label>
                    隔板材质
                    <select value={safePartitionPanelMaterial} onChange={(event) => setPartitionPanelMaterial(event.target.value as BoardMaterial)}>
                      {boardMaterials.map((materialOption) => (
                        <option key={materialOption} value={materialOption}>{materialOption}</option>
                      ))}
                    </select>
                  </label>
                </div>
              )}

              <div className="action-row">
                <button type="button" className="ghost-button" onClick={resetBoardMaterialSelections}>
                  恢复默认材质
                </button>
              </div>

              <p className="hint-text">结构板材面积与成本会实时计入材料清单。</p>
                </>
              )}
            </fieldset>

            <fieldset>
              <legend>
                <button type="button" className="legend-toggle-btn" onClick={() => toggleSection('material')}>
                  <span className="legend-toggle-title">材料</span>
                  <span className="legend-toggle-icon" aria-hidden="true">{sectionCollapsed.material ? '▸' : '▾'}</span>
                </button>
              </legend>
              {!sectionCollapsed.material && (
                <>
              <label>
                型材表面
                <select value={profileFinish} onChange={(event) => setProfileFinish(event.target.value as ProfileFinish)}>
                  {profileFinishes.map((option) => (
                    <option key={option} value={option}>{option}</option>
                  ))}
                </select>
              </label>
              <label>
                连接件材料
                <select value={connectorMaterial} onChange={(event) => setConnectorMaterial(event.target.value as ConnectorMaterial)}>
                  {connectorMaterials.map((option) => (
                    <option key={option} value={option}>{option}</option>
                  ))}
                </select>
              </label>
              <div className="door-column-group">
                <p>连接件单价（元/个）</p>
                <div className="height-grid">
                  {connectorMaterials.map((materialOption) => (
                    <label key={`connector-cost-${materialOption}`} className="height-item">
                      {materialOption}
                      <input
                        type="number"
                        min={1}
                        max={200}
                        value={safeConnectorMaterialCosts[materialOption]}
                        onChange={(event) => {
                          const nextValue = clamp(Math.round(numberFromString(event.target.value, safeConnectorMaterialCosts[materialOption])), 1, 200);
                          setConnectorMaterialCosts((currentCosts) => ({
                            ...currentCosts,
                            [materialOption]: nextValue,
                          }));
                        }}
                      />
                    </label>
                  ))}
                </div>
              </div>
              <label>
                柜门材质
                <select value={doorMaterial} onChange={(event) => setDoorMaterial(event.target.value as DoorMaterial)}>
                  {doorMaterials.map((option) => (
                    <option key={option} value={option}>{option}</option>
                  ))}
                </select>
              </label>
              <div className="door-column-group">
                <p>板材单价（元/㎡）</p>
                <div className="height-grid">
                  {boardMaterials.map((materialOption) => (
                    <label key={`board-cost-${materialOption}`} className="height-item">
                      {materialOption}
                      <input
                        type="number"
                        min={20}
                        max={500}
                        value={safeBoardMaterialCosts[materialOption]}
                        onChange={(event) => {
                          const nextValue = clamp(Math.round(numberFromString(event.target.value, safeBoardMaterialCosts[materialOption])), 20, 500);
                          setBoardMaterialCosts((currentCosts) => ({
                            ...currentCosts,
                            [materialOption]: nextValue,
                          }));
                        }}
                      />
                    </label>
                  ))}
                </div>
                <div className="action-row">
                  <button type="button" className="ghost-button" onClick={resetBoardMaterialCosts}>
                    恢复默认单价
                  </button>
                </div>
              </div>
                </>
              )}
            </fieldset>

          </aside>

          <section className="content-stack">
            <section className="panel preview">
              <div className="panel-heading">
                <div>
                  <h2>实时预览</h2>
                  <p>按列展示，每列可单独设层数。</p>
                </div>
                <div className="preview-chip">
                  {profileFinish} · {connectorMaterial} · {doorMaterial}
                </div>
              </div>

              <div className="preview-main">
                <div className="preview-canvas-shell">
                  <svg
                    ref={svgRef}
                    className="frame-canvas"
                    style={{ minWidth: `${previewCanvasMinWidth}px`, cursor: previewCursor }}
                    viewBox={`0 0 ${preview.viewWidth} ${preview.viewHeight}`}
                    role="img"
                    aria-label="铝型材框架预览图"
                  >
                  <defs>
                    <linearGradient id="wireFill" x1="0" x2="0" y1="0" y2="1">
                      <stop offset="0%" stopColor="rgba(255,255,255,0.08)" />
                      <stop offset="100%" stopColor="rgba(255,255,255,0.03)" />
                    </linearGradient>
                    <marker id="dimArrow" viewBox="0 0 10 10" refX="5" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
                      <path d="M 0 0 L 10 5 L 0 10 z" fill="rgba(255, 210, 132, 0.9)" />
                    </marker>
                  </defs>

                <line x1={preview.frameX} y1={preview.frameY + preview.frameHeight + 22} x2={preview.frameX} y2={preview.frameY + preview.frameHeight + 8} stroke="rgba(255, 210, 132, 0.55)" strokeWidth="1.5" />
                <line x1={preview.frameX + preview.frameWidth} y1={preview.frameY + preview.frameHeight + 22} x2={preview.frameX + preview.frameWidth} y2={preview.frameY + preview.frameHeight + 8} stroke="rgba(255, 210, 132, 0.55)" strokeWidth="1.5" />
                <line
                  x1={preview.frameX + 6}
                  y1={preview.frameY + preview.frameHeight + 22}
                  x2={preview.frameX + preview.frameWidth - 6}
                  y2={preview.frameY + preview.frameHeight + 22}
                  stroke="rgba(255, 210, 132, 0.9)"
                  strokeWidth="1.8"
                  markerStart="url(#dimArrow)"
                  markerEnd="url(#dimArrow)"
                />
                <rect
                  x={preview.frameX + preview.frameWidth / 2 - widthLabelBoxWidth / 2}
                  y={preview.frameY + preview.frameHeight + 24}
                  width={widthLabelBoxWidth}
                  height={22}
                  rx="6"
                  fill="rgba(6, 10, 16, 0.82)"
                  stroke="rgba(255, 255, 255, 0.16)"
                />
                <text x={preview.frameX + preview.frameWidth / 2} y={preview.frameY + preview.frameHeight + 42} className="svg-label" textAnchor="middle">{widthDimensionLabel}</text>

                <line x1={preview.frameX - 22} y1={preview.frameY} x2={preview.frameX - 8} y2={preview.frameY} stroke="rgba(255, 210, 132, 0.55)" strokeWidth="1.5" />
                <line x1={preview.frameX - 22} y1={preview.frameY + preview.frameHeight} x2={preview.frameX - 8} y2={preview.frameY + preview.frameHeight} stroke="rgba(255, 210, 132, 0.55)" strokeWidth="1.5" />
                <line
                  x1={preview.frameX - 22}
                  y1={preview.frameY + 6}
                  x2={preview.frameX - 22}
                  y2={preview.frameY + preview.frameHeight - 6}
                  stroke="rgba(255, 210, 132, 0.9)"
                  strokeWidth="1.8"
                  markerStart="url(#dimArrow)"
                  markerEnd="url(#dimArrow)"
                />
                <rect
                  x="16"
                  y={preview.frameY + preview.frameHeight / 2 - (heightDimensionLines.length === 2 ? 8 : 0) - 14}
                  width={heightLabelBoxWidth}
                  height={heightLabelBoxHeight}
                  rx="6"
                  fill="rgba(6, 10, 16, 0.82)"
                  stroke="rgba(255, 255, 255, 0.16)"
                />
                <text x="24" y={preview.frameY + preview.frameHeight / 2 - (heightDimensionLines.length === 2 ? 8 : 0)} className="svg-label" textAnchor="start">
                  {heightDimensionLines.map((line, index) => (
                    <tspan key={`height-line-${index}`} x="24" dy={index === 0 ? 0 : 18}>{line}</tspan>
                  ))}
                </text>

                <line x1={preview.frameX - 10} y1={preview.frameY - 8} x2={preview.frameX + 2} y2={preview.frameY + 4} stroke="rgba(255, 210, 132, 0.55)" strokeWidth="1.5" />
                <line x1={preview.depthX - 10} y1={preview.depthY - 8} x2={preview.depthX + 2} y2={preview.depthY + 4} stroke="rgba(255, 210, 132, 0.55)" strokeWidth="1.5" />
                <line
                  x1={preview.frameX - 10}
                  y1={preview.frameY - 8}
                  x2={preview.depthX - 10}
                  y2={preview.depthY - 8}
                  stroke="rgba(255, 210, 132, 0.9)"
                  strokeWidth="1.8"
                  markerStart="url(#dimArrow)"
                  markerEnd="url(#dimArrow)"
                />
                <text x={preview.frameX + preview.depthOffset / 2 - 10} y={preview.depthY - 24} className="svg-label" textAnchor="middle">{depthDimensionLabel}</text>

                <g className="resize-handle-group" data-active={dragResizeState?.type === 'width'}>
                  <line
                    x1={preview.frameX + preview.frameWidth}
                    y1={preview.frameY + 24}
                    x2={preview.frameX + preview.frameWidth}
                    y2={preview.frameY + preview.frameHeight - 24}
                    className="resize-handle-line"
                  />
                  <circle
                    cx={preview.frameX + preview.frameWidth}
                    cy={preview.frameY + preview.frameHeight / 2}
                    r="13"
                    className="resize-handle-hit resize-handle-ew"
                    onPointerDown={(event) => startResizeDrag('width', event)}
                    onPointerMove={moveResizeDrag}
                    onPointerUp={endResizeDrag}
                    onPointerCancel={endResizeDrag}
                  />
                  <circle
                    cx={preview.frameX + preview.frameWidth}
                    cy={preview.frameY + preview.frameHeight / 2}
                    r="6"
                    className="resize-handle-dot"
                    pointerEvents="none"
                  />
                </g>

                <g className="resize-handle-group" data-active={dragResizeState?.type === 'height'}>
                  <line
                    x1={preview.frameX + 24}
                    y1={preview.frameY + preview.frameHeight}
                    x2={preview.frameX + preview.frameWidth - 24}
                    y2={preview.frameY + preview.frameHeight}
                    className="resize-handle-line"
                  />
                  <circle
                    cx={preview.frameX + preview.frameWidth / 2}
                    cy={preview.frameY + preview.frameHeight}
                    r="13"
                    className="resize-handle-hit resize-handle-ns"
                    onPointerDown={(event) => startResizeDrag('height', event)}
                    onPointerMove={moveResizeDrag}
                    onPointerUp={endResizeDrag}
                    onPointerCancel={endResizeDrag}
                  />
                  <circle
                    cx={preview.frameX + preview.frameWidth / 2}
                    cy={preview.frameY + preview.frameHeight}
                    r="6"
                    className="resize-handle-dot"
                    pointerEvents="none"
                  />
                </g>

                <g className="resize-handle-group" data-active={dragResizeState?.type === 'depth'}>
                  <line
                    x1={preview.depthHandleX}
                    y1={preview.depthHandleY}
                    x2={preview.depthX - 10}
                    y2={preview.depthY - 8}
                    className="resize-handle-line"
                  />
                  <circle
                    cx={preview.depthHandleX}
                    cy={preview.depthHandleY}
                    r="13"
                    className="resize-handle-hit resize-handle-depth"
                    onPointerDown={(event) => startResizeDrag('depth', event)}
                    onPointerMove={moveResizeDrag}
                    onPointerUp={endResizeDrag}
                    onPointerCancel={endResizeDrag}
                  />
                  <circle
                    cx={preview.depthHandleX}
                    cy={preview.depthHandleY}
                    r="6"
                    className="resize-handle-dot"
                    pointerEvents="none"
                  />
                </g>

                <polygon points={`${preview.frameX},${preview.frameY} ${preview.depthX},${preview.depthY} ${preview.depthX + preview.frameWidth},${preview.depthY} ${preview.frameX + preview.frameWidth},${preview.frameY}`} fill="url(#wireFill)" stroke={preview.frameTint} strokeWidth="1.5" />
                <polygon points={`${preview.frameX},${preview.frameY + preview.frameHeight} ${preview.depthX},${preview.depthY + preview.frameHeight} ${preview.depthX + preview.frameWidth},${preview.depthY + preview.frameHeight} ${preview.frameX + preview.frameWidth},${preview.frameY + preview.frameHeight}`} fill="rgba(255,255,255,0.02)" stroke={preview.frameTint} strokeWidth="1.5" />

                <rect x={preview.frameX} y={preview.frameY} width={preview.frameWidth} height={preview.frameHeight} rx="0" fill="none" stroke={preview.frameTint} strokeWidth="3" />
                <rect x={preview.depthX} y={preview.depthY} width={preview.frameWidth} height={preview.frameHeight} rx="0" fill="none" stroke={preview.frameTint} strokeWidth="3" opacity="0.45" />

                <line x1={preview.frameX} y1={preview.frameY} x2={preview.depthX} y2={preview.depthY} stroke={preview.frameTint} strokeWidth="2" />
                <line x1={preview.frameX + preview.frameWidth} y1={preview.frameY} x2={preview.depthX + preview.frameWidth} y2={preview.depthY} stroke={preview.frameTint} strokeWidth="2" />
                <line x1={preview.frameX} y1={preview.frameY + preview.frameHeight} x2={preview.depthX} y2={preview.depthY + preview.frameHeight} stroke={preview.frameTint} strokeWidth="2" />
                <line x1={preview.frameX + preview.frameWidth} y1={preview.frameY + preview.frameHeight} x2={preview.depthX + preview.frameWidth} y2={preview.depthY + preview.frameHeight} stroke={preview.frameTint} strokeWidth="2" />

                {preview.columnWidths.map((columnWidth, columnIndex) => {
                  const x = preview.columnPositions[columnIndex];
                  const columnWidthMm = columnWidthMmList[columnIndex] ?? Math.round(safeWidth / safeColumnCount);
                  const netHeights = netColumnLayerHeightsMmList[columnIndex] ?? [];
                  const layerCount = preview.safeColumnLayers[columnIndex];
                  const netHeightTotal = netHeights.reduce((sum, current) => sum + current, 0) || Math.max(120, safeHeight - (layerCount + 1) * safeLayerThickness);
                  const totalShelfThickness = (layerCount + 1) * preview.shelfThickness;
                  const availableHeight = Math.max(30, preview.frameHeight - totalShelfThickness);

                  const rowHeights = netHeights.map((netHeight) => availableHeight * (netHeight / netHeightTotal));
                  const rowStarts = rowHeights.reduce<number[]>((starts, currentHeight, rowIndex) => {
                    if (rowIndex === 0) {
                      starts.push(preview.frameY + preview.shelfThickness);
                      return starts;
                    }

                    starts.push(starts[rowIndex - 1] + rowHeights[rowIndex - 1] + preview.shelfThickness);
                    return starts;
                  }, []);
                  const labelLineY = preview.frameY - 10;
                  const labelTextY = labelLineY - 5;
                  const labelLineStartX = x + 6;
                  const labelLineEndX = x + columnWidth - 6;

                  return (
                    <g key={`column-${columnIndex}`}>
                      <rect x={x} y={preview.frameY} width={columnWidth} height={preview.frameHeight} fill={columnIndex % 2 === 0 ? 'rgba(255,255,255,0.05)' : 'rgba(255,255,255,0.02)'} stroke="rgba(255,255,255,0.05)" strokeWidth="1" />
                      <line
                        x1={labelLineStartX}
                        y1={labelLineY}
                        x2={labelLineEndX}
                        y2={labelLineY}
                        stroke="rgba(255, 210, 132, 0.84)"
                        strokeWidth="1.2"
                        markerStart="url(#dimArrow)"
                        markerEnd="url(#dimArrow)"
                      />
                      <text
                        x={x + columnWidth / 2}
                        y={labelTextY}
                        className="svg-label svg-label-top"
                        textAnchor="middle"
                      >
                        净宽 {columnWidthMm} mm
                      </text>

                      {Array.from({ length: layerCount - 1 }, (_, rowIndex) => {
                        const rowY = rowStarts[rowIndex] + rowHeights[rowIndex] + preview.shelfThickness / 2;
                        return <line key={rowIndex} x1={x} y1={rowY} x2={x + columnWidth} y2={rowY} stroke="rgba(38, 48, 60, 0.9)" strokeWidth={preview.shelfThickness} />;
                      })}

                      {doorMaterial !== '无柜门' && Array.from({ length: layerCount }, (_, rowIndex) => {
                        const hasDoor = preview.safeDoorSelections[columnIndex]?.[rowIndex] ?? true;
                        if (!hasDoor) {
                          return null;
                        }

                        const rowY = rowStarts[rowIndex];
                        const rowHeight = rowHeights[rowIndex];
                        const insetX = Math.min(10, columnWidth * 0.12);
                        const insetY = Math.min(8, rowHeight * 0.18);
                        const panelX = x + insetX;
                        const panelY = rowY + insetY;
                        const panelWidth = Math.max(14, columnWidth - insetX * 2);
                        const panelHeight = Math.max(14, rowHeight - insetY * 2);
                        const handleX = panelX + panelWidth - 8;
                        const handleY1 = panelY + panelHeight * 0.3;
                        const handleY2 = panelY + panelHeight * 0.7;

                        return (
                          <g key={`door-${rowIndex}`}>
                            <rect x={panelX} y={panelY} width={panelWidth} height={panelHeight} rx="0" fill={preview.doorFill} stroke={preview.doorStroke} strokeWidth="1.4" />
                            <line x1={handleX} y1={handleY1} x2={handleX} y2={handleY2} stroke={preview.handleFill} strokeWidth="2" strokeLinecap="round" />
                          </g>
                        );
                      })}

                      {Array.from({ length: layerCount }, (_, rowIndex) => {
                        const rowY = rowStarts[rowIndex];
                        const rowHeight = rowHeights[rowIndex];
                        const labelValue = netHeights[rowIndex] ?? 0;
                        return (
                          <text
                            key={`height-label-${rowIndex}`}
                            x={x + 14}
                            y={rowY + rowHeight / 2 + 4}
                            className="svg-label"
                          >
                            {labelValue} mm
                          </text>
                        );
                      })}
                    </g>
                  );
                })}

                {preview.columnPositions.slice(1).map((position, index) => (
                  <line key={`divider-${index}`} x1={position} y1={preview.frameY} x2={position} y2={preview.frameY + preview.frameHeight} stroke={preview.frameTint} strokeWidth="2" />
                ))}

                {preview.columnPositions.slice(1).map((position, index) => (
                  <g key={`divider-handle-${index}`} className="column-divider-handle-group" data-active={dragDividerState?.dividerIndex === index}>
                    <line
                      x1={position}
                      y1={preview.frameY + 20}
                      x2={position}
                      y2={preview.frameY + preview.frameHeight - 20}
                      className="column-divider-track"
                    />
                    <circle
                      cx={position}
                      cy={preview.frameY + preview.frameHeight / 2}
                      r="12"
                      className="column-divider-hit"
                      onPointerDown={(event) => startDividerDrag(index, event)}
                      onPointerMove={moveDividerDrag}
                      onPointerUp={endDividerDrag}
                      onPointerCancel={endDividerDrag}
                    />
                    <path
                      d={`M ${position - 4} ${preview.frameY + preview.frameHeight / 2} L ${position + 4} ${preview.frameY + preview.frameHeight / 2}`}
                      className="column-divider-dot"
                      pointerEvents="none"
                    />
                  </g>
                ))}

                {dragHintState && (
                  <g className="drag-hint">
                    <rect
                      x={dragHintState.x - Math.max(54, Math.round(dragHintState.label.length * 4.2))}
                      y={dragHintState.y - 18}
                      width={Math.max(108, Math.round(dragHintState.label.length * 8.4))}
                      height="24"
                      rx="7"
                      className="drag-hint-box"
                    />
                    <text x={dragHintState.x} y={dragHintState.y - 2} textAnchor="middle" className="drag-hint-text">
                      {dragHintState.label}
                    </text>
                  </g>
                )}

                  </svg>
                </div>

              </div>

              <div className="summary-grid">
                <article>
                  <span>型材总长度</span>
                  <strong>{formatNumber(stats.profileLength)} mm</strong>
                </article>
                <article>
                  <span>连接件数量</span>
                  <strong>{stats.connectorCount} 个</strong>
                </article>
                <article>
                  <span>柜门面积</span>
                  <strong>{stats.doorArea.toFixed(2)} ㎡</strong>
                </article>
                <article>
                  <span>预估成本</span>
                  <strong>¥ {formatNumber(stats.materialCost)}</strong>
                </article>
              </div>
            </section>

            <section className="panel material-panel">
              <div className="panel-heading compact">
                <div>
                  <h2>材料清单</h2>
                  <p>按当前尺寸换算出建议采购用量。</p>
                </div>
                <div className="material-heading-actions">
                  <button type="button" className="preview-chip preview-chip-action preview-chip-static" tabIndex={-1} aria-label="自动换算状态">
                    自动换算
                  </button>
                  <button type="button" className="preview-chip preview-chip-action" onClick={exportMaterialListToExcel}>
                    导出 Excel
                  </button>
                </div>
              </div>

              <div className="table-shell">
                <table>
                  <thead>
                    <tr>
                      <th>项目</th>
                      <th>规格</th>
                      <th>数量</th>
                      <th>合计</th>
                    </tr>
                  </thead>
                  <tbody>
                    {materialList.map((item) => (
                      <tr key={item.name}>
                        <td>
                          <strong>{item.name}</strong>
                          <span>{item.note}</span>
                        </td>
                        <td>{item.spec}</td>
                        <td>
                          {item.quantity} {item.unit}
                        </td>
                        <td>{item.total}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </section>
        </section>
      </main>
    </div>
  );
}
