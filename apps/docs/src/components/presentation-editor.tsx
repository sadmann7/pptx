"use client";

import * as React from "react";

import type {
  ActiveTextBoxStyle,
  ActiveTextStyle,
  EditOperation,
  NodeOrder,
  ParagraphAlign,
  ParagraphStyle,
  PresentationLayout,
  PresentationStore,
  TableCellAddress,
  TableCellVerticalAlign,
  TableChange,
  TableOptions,
  TextAutofit,
  TextBoxStyle,
  TextStyle,
  TextVerticalAlign,
  UseSelectionResult,
} from "@diceui/pptx";
import {
  copyNodes,
  getLayoutGroups,
  getPresentationFonts,
  getPresetShapePath,
  getTableCellOrigin,
  useHistory,
  usePresentation,
  useSelection,
  useSlide,
} from "@diceui/pptx";
import type {
  DragEndEvent,
  DragStartEvent,
  DropAnimation,
} from "@dnd-kit/core";
import {
  DndContext,
  DragOverlay,
  PointerSensor,
  closestCenter,
  defaultDropAnimation,
  defaultDropAnimationSideEffects,
  useSensor,
  useSensors,
} from "@dnd-kit/core";
import {
  restrictToFirstScrollableAncestor,
  restrictToVerticalAxis,
} from "@dnd-kit/modifiers";
import {
  SortableContext,
  useSortable,
  verticalListSortingStrategy,
} from "@dnd-kit/sortable";
import { CSS } from "@dnd-kit/utilities";
import { Button, buttonVariants } from "@pptx/ui/components/button";
import {
  ContextMenu,
  ContextMenuContent,
  ContextMenuItem,
  ContextMenuLabel,
  ContextMenuRadioGroup,
  ContextMenuRadioItem,
  ContextMenuSeparator,
  ContextMenuSub,
  ContextMenuSubContent,
  ContextMenuSubTrigger,
  ContextMenuTrigger,
} from "@pptx/ui/components/context-menu";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuCheckboxItem,
  DropdownMenuGroup,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuSeparator,
  DropdownMenuShortcut,
  DropdownMenuTrigger,
} from "@pptx/ui/components/dropdown-menu";
import {
  Empty,
  EmptyContent,
  EmptyDescription,
  EmptyHeader,
  EmptyMedia,
  EmptyTitle,
} from "@pptx/ui/components/empty";
import { Input } from "@pptx/ui/components/input";
import { Kbd, KbdGroup } from "@pptx/ui/components/kbd";
import {
  Popover,
  PopoverContent,
  PopoverTrigger,
} from "@pptx/ui/components/popover";
import {
  Presentation,
  PresentationContent,
  PresentationControls,
  PresentationError,
  PresentationLayoutPreview,
  PresentationLoading,
  PresentationProvider,
  PresentationSelection,
  PresentationSlide,
  PresentationThumbnailItem,
  PresentationThumbnailItemNumber,
  PresentationThumbnailItemPreview,
  PresentationThumbnailList,
  PresentationViewport,
} from "@pptx/ui/components/presentation";
import { PresentationZoomSelect } from "@pptx/ui/components/presentation-zoom-select";
import {
  Select,
  SelectContent,
  SelectGroup,
  SelectItem,
  SelectLabel,
  SelectTrigger,
  SelectValue,
} from "@pptx/ui/components/select";
import {
  Toolbar,
  ToolbarInput,
  ToolbarButton,
  ToolbarSeparator,
} from "@pptx/ui/components/toolbar";
import {
  Tooltip,
  TooltipContent,
  TooltipProvider,
  TooltipTrigger,
} from "@pptx/ui/components/tooltip";
import { useIsMac } from "@pptx/ui/hooks/use-is-mac";
import { useIsMobile } from "@pptx/ui/hooks/use-mobile";
import { cn } from "@pptx/ui/lib/utils";
import {
  AlignVerticalJustifyCenterIcon,
  AlignVerticalJustifyEndIcon,
  AlignVerticalJustifyStartIcon,
  BanIcon,
  BaselineIcon,
  BetweenHorizontalEndIcon,
  BetweenHorizontalStartIcon,
  BetweenVerticalEndIcon,
  BetweenVerticalStartIcon,
  BoldIcon,
  CheckIcon,
  ChevronDownIcon,
  CopyPlusIcon,
  DownloadIcon,
  FolderOpenIcon,
  Grid2x2PlusIcon,
  GroupIcon,
  HighlighterIcon,
  ImageIcon,
  ItalicIcon,
  LayersIcon,
  LayoutTemplateIcon,
  LinkIcon,
  ListChevronsUpDownIcon,
  ListIcon,
  ListIndentDecreaseIcon,
  ListIndentIncreaseIcon,
  ListOrderedIcon,
  MinusIcon,
  PaintBucketIcon,
  PencilLineIcon,
  PlusIcon,
  PresentationIcon,
  Redo2Icon,
  ShapesIcon,
  SquareDashedMousePointerIcon,
  StrikethroughIcon,
  TableCellsMergeIcon,
  TableCellsSplitIcon,
  TableIcon,
  TextAlignCenterIcon,
  TextAlignEndIcon,
  TextAlignJustifyIcon,
  TextAlignStartIcon,
  Trash2Icon,
  TypeIcon,
  UngroupIcon,
  UnderlineIcon,
  Undo2Icon,
} from "lucide-react";
import { toast } from "sonner";

// The default drop side effect hides the source item, so its focus ring
// would only reappear ~250 ms after pointer release.
const DROP_ANIMATION: DropAnimation = {
  ...defaultDropAnimation,
  sideEffects: defaultDropAnimationSideEffects({ styles: { active: {} } }),
};

const COLORS = [
  { name: "Black", value: "#000000" },
  { name: "Neutral", value: "#737373" },
  { name: "White", value: "#FFFFFF" },
  { name: "Red", value: "#E7000B" },
  { name: "Orange", value: "#FF6900" },
  { name: "Amber", value: "#FE9A00" },
  { name: "Green", value: "#00A63E" },
  { name: "Blue", value: "#155DFC" },
  { name: "Violet", value: "#7F22FE" },
  { name: "Pink", value: "#E60076" },
];

// Light, so dark text stays readable on them.
const HIGHLIGHT_COLORS = [
  { name: "Bright yellow", value: "#FFFF00" },
  { name: "Yellow", value: "#FFF085" },
  { name: "Orange", value: "#FFD6A8" },
  { name: "Red", value: "#FFC9C9" },
  { name: "Pink", value: "#FCCEE8" },
  { name: "Violet", value: "#DDD6FF" },
  { name: "Blue", value: "#BEDBFF" },
  { name: "Cyan", value: "#A2F4FD" },
  { name: "Green", value: "#B9F8CF" },
  { name: "Gray", value: "#E5E5E5" },
];

const ALIGNMENTS = [
  { align: "left", label: "Align left", icon: TextAlignStartIcon },
  { align: "center", label: "Align center", icon: TextAlignCenterIcon },
  { align: "right", label: "Align right", icon: TextAlignEndIcon },
  { align: "justify", label: "Justify", icon: TextAlignJustifyIcon },
] as const;

const TEXT_TOGGLES = [
  { key: "bold", label: "Bold", icon: BoldIcon },
  { key: "italic", label: "Italic", icon: ItalicIcon },
  { key: "underline", label: "Underline", icon: UnderlineIcon },
  { key: "strikethrough", label: "Strikethrough", icon: StrikethroughIcon },
] as const;

const LISTS = [
  {
    list: "bullet",
    label: "Bulleted list",
    shortcut: ["mod", "shift", "8"],
    icon: ListIcon,
  },
  {
    list: "number",
    label: "Numbered list",
    shortcut: ["mod", "shift", "7"],
    icon: ListOrderedIcon,
  },
] as const;

const LINE_SPACINGS = [1, 1.15, 1.5, 2];
const PARAGRAPH_SPACING = 10;
const MAX_LEVEL = 8;

const ARRANGE = [
  { order: "front", label: "Bring to front", shortcut: ["mod", "shift", "]"] },
  { order: "forward", label: "Bring forward", shortcut: ["mod", "]"] },
  { order: "backward", label: "Send backward", shortcut: ["mod", "["] },
  { order: "back", label: "Send to back", shortcut: ["mod", "shift", "["] },
] as const satisfies readonly {
  order: NodeOrder;
  label: string;
  shortcut: readonly string[];
}[];

const TABLE_INSERTS = [
  {
    change: { type: "insertRow", side: "above" },
    label: "Insert row above",
    icon: BetweenHorizontalStartIcon,
  },
  {
    change: { type: "insertRow", side: "below" },
    label: "Insert row below",
    icon: BetweenHorizontalEndIcon,
  },
  {
    change: { type: "insertColumn", side: "left" },
    label: "Insert column left",
    icon: BetweenVerticalStartIcon,
  },
  {
    change: { type: "insertColumn", side: "right" },
    label: "Insert column right",
    icon: BetweenVerticalEndIcon,
  },
] as const satisfies readonly {
  change: TableChange;
  label: string;
  icon: React.ElementType;
}[];

const TABLE_DELETES = [
  { change: { type: "deleteRow" }, label: "Delete row" },
  { change: { type: "deleteColumn" }, label: "Delete column" },
] as const satisfies readonly { change: TableChange; label: string }[];

function getIsOn(value: string | undefined): boolean {
  return value === "1" || value === "true";
}

function getCanSplitCell(
  nodes: UseSelectionResult["nodes"],
  cell: TableCellAddress | null,
): boolean {
  const table = nodes[0];
  if (!cell || table?.nodeType !== "table") return false;
  const origin = getTableCellOrigin(table, cell);
  const merged = table.rows[origin.row]?.cells[origin.column];
  return merged != null && (merged.gridSpan > 1 || merged.rowSpan > 1);
}

// The font sizes OOXML allows, in points.
const MIN_FONT_SIZE = 1;
const MAX_FONT_SIZE = 4000;

const COMMON_FONTS = [
  "Arial",
  "Calibri",
  "Georgia",
  "Helvetica",
  "Times New Roman",
  "Verdana",
];

const PPTX_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.presentationml.presentation";

function getIsAbortError(error: unknown): boolean {
  return error instanceof DOMException && error.name === "AbortError";
}

function onEditError(error: unknown) {
  // Opening another deck drops edits still running on the last one.
  if (getIsAbortError(error)) return;
  toast.error(error instanceof Error ? error.message : "Edit failed");
}

function onHistoryError(action: "undo" | "redo", error: unknown) {
  if (getIsAbortError(error)) return;
  toast.error(`Couldn't ${action} the last change`);
}

function run(action: () => Promise<unknown>) {
  action().catch(onEditError);
}

// A failure shows through the selection's `onNodeDelete`.
function runDelete(remove: () => Promise<unknown>) {
  remove().catch(() => {});
}

interface PresentationEditorProps {
  store: PresentationStore;
  className?: string;
  header?: React.ReactNode;
  toolbar?: boolean;
  floatingToolbar?: boolean;
  opensOnLoad?: boolean;
  children?: React.ReactNode;
}

export function PresentationEditor({
  store,
  className,
  header,
  toolbar = true,
  floatingToolbar = false,
  opensOnLoad = false,
  children,
}: PresentationEditorProps) {
  const fileInputId = React.useId();
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const openedFileRef = React.useRef(false);
  const editorRef = React.useRef<HTMLDivElement>(null);

  // Focus moved by script after a click matches :focus-visible too.
  React.useEffect(() => {
    function onInput({ type }: Event) {
      editorRef.current?.toggleAttribute(
        "data-pointer",
        type === "pointerdown",
      );
    }
    document.addEventListener("pointerdown", onInput, true);
    document.addEventListener("keydown", onInput, true);
    return () => {
      document.removeEventListener("pointerdown", onInput, true);
      document.removeEventListener("keydown", onInput, true);
    };
  }, []);

  const takeOpenedFileFocus = React.useCallback(() => {
    const opened = openedFileRef.current;
    openedFileRef.current = false;
    return opened;
  }, []);

  async function onFileChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    openedFileRef.current = true;
    try {
      await store.load(file, { defaultSlideIndex: 0, readOnly: false });
    } catch (error) {
      openedFileRef.current = false;
      // Without a deck the editor shows `store.error`; with one, the deck stays on screen.
      if (getIsAbortError(error) || store.getState().status !== "ready") return;
      toast.error(`Couldn't open ${file.name}`, {
        description: "The file may be damaged or not a .pptx presentation.",
      });
    }
  }

  return (
    <div
      ref={editorRef}
      data-slot="presentation-editor"
      className={cn(
        "group/editor flex flex-col overflow-hidden rounded-md border",
        className,
      )}
    >
      <input
        ref={fileInputRef}
        id={fileInputId}
        type="file"
        accept=".pptx"
        hidden
        onChange={(event) => void onFileChange(event)}
      />
      <PresentationProvider store={store}>
        {header}
        {toolbar && (
          <EditorToolbar
            store={store}
            onOpen={() => fileInputRef.current?.click()}
          />
        )}
        <Presentation className="min-h-0 flex-1">
          {opensOnLoad && <ThumbnailListPlaceholder />}
          <SortableThumbnailList
            store={store}
            initialFocus={takeOpenedFileFocus}
          />
          <PresentationContent>
            <PresentationLoading className="bg-background/80 text-foreground" />
            <PresentationError />
            <EditorEmpty fileInputId={fileInputId} />
            <CanvasContextMenu store={store}>
              <PresentationViewport autoFit autoFitPadding={12} scrollZoom>
                <PresentationSlide className="ring-ring empty:hidden! group-not-data-pointer/editor:has-[[data-mode=idle]:focus-visible]:ring-2">
                  <PresentationSelection
                    undoRedoShortcuts
                    onUndo={(_status, error) => {
                      if (error) onHistoryError("undo", error);
                    }}
                    onRedo={(_status, error) => {
                      if (error) onHistoryError("redo", error);
                    }}
                    onNodeDelete={(_nodeId, error) => {
                      if (error && !getIsAbortError(error))
                        toast.error("Couldn't delete the selection", {
                          id: "delete-error",
                        });
                    }}
                  />
                </PresentationSlide>
              </PresentationViewport>
            </CanvasContextMenu>
            <CopyErrors />
            <MultiSelectBar />
            {floatingToolbar && <FloatingToolbar store={store} />}
          </PresentationContent>
        </Presentation>
        {children}
      </PresentationProvider>
    </div>
  );
}

// The thumbnail list renders nothing without a deck. Below `md` it overlays the
// slide, so only wider screens need its width held.
function ThumbnailListPlaceholder() {
  const { presentation } = usePresentation();
  if (presentation) return null;

  return (
    <div
      aria-hidden="true"
      className="w-40 shrink-0 border-r bg-background max-md:hidden"
    />
  );
}

function EditorEmpty({ fileInputId }: { fileInputId: string }) {
  const { status } = usePresentation();
  if (status !== "idle") return null;

  return (
    <Empty className="absolute inset-0 z-10">
      <EmptyHeader>
        <EmptyMedia variant="icon">
          <PresentationIcon />
        </EmptyMedia>
        <EmptyTitle>No presentation open</EmptyTitle>
        <EmptyDescription>
          Pick a .pptx file to render it here, then edit, reorder, and save it
          back.
        </EmptyDescription>
      </EmptyHeader>
      <EmptyContent>
        <label
          htmlFor={fileInputId}
          className={cn(buttonVariants({ size: "sm" }), "cursor-pointer")}
        >
          Choose file
        </label>
      </EmptyContent>
    </Empty>
  );
}

const APPLE_KEYS: Record<string, string> = { mod: "⌘", shift: "⇧", alt: "⌥" };
const OTHER_KEYS: Record<string, string> = {
  mod: "Ctrl",
  shift: "Shift",
  alt: "Alt",
};

function Shortcut({
  keys,
  className,
}: {
  keys: readonly string[];
  className?: string;
}) {
  const isMac = useIsMac();
  const names = isMac ? APPLE_KEYS : OTHER_KEYS;
  return (
    <KbdGroup className={className}>
      {keys.map((key) => (
        <Kbd key={key}>{names[key] ?? key}</Kbd>
      ))}
    </KbdGroup>
  );
}

interface ToolbarIconButtonProps extends React.ComponentProps<typeof Button> {
  label: string;
  shortcut?: readonly string[];
  pressed?: boolean;
}

function ToolbarIconButton({
  label,
  shortcut,
  pressed,
  disabled,
  onClick,
  children,
  ...props
}: ToolbarIconButtonProps) {
  return (
    <Tooltip>
      <TooltipTrigger
        render={
          <ToolbarButton
            aria-label={label}
            aria-pressed={pressed}
            disabled={disabled}
            onClick={onClick}
            render={
              <Button
                variant={pressed ? "secondary" : "ghost"}
                size="icon-sm"
                {...props}
              />
            }
          >
            {children}
          </ToolbarButton>
        }
      />
      <TooltipContent>
        {label}
        {shortcut && <Shortcut keys={shortcut} className="ml-1.5" />}
      </TooltipContent>
    </Tooltip>
  );
}

interface ToolbarMenuTriggerProps {
  label: string;
  disabled?: boolean;
  active?: boolean;
  chevron?: boolean;
  className?: string;
  children: React.ReactNode;
}

function ToolbarMenuTrigger({
  label,
  disabled,
  active,
  chevron = false,
  className,
  children,
}: ToolbarMenuTriggerProps) {
  return (
    <Tooltip>
      <TooltipTrigger
        render={
          <DropdownMenuTrigger
            render={
              <ToolbarButton
                aria-label={label}
                disabled={disabled}
                render={
                  <Button
                    variant={active ? "secondary" : "ghost"}
                    size="icon-sm"
                    className={cn(
                      chevron && "h-7 w-auto gap-0.5 px-1.5",
                      className,
                    )}
                  />
                }
              />
            }
          />
        }
      >
        {children}
        {chevron && (
          <ChevronDownIcon className="size-3 text-muted-foreground" />
        )}
      </TooltipTrigger>
      <TooltipContent>{label}</TooltipContent>
    </Tooltip>
  );
}

interface ColorMenuProps {
  label: string;
  icon: React.ComponentType<{ className?: string }>;
  value?: string | null;
  colors?: readonly { name: string; value: string }[];
  onSelect: (color: string) => void;
  noneLabel?: string;
  onNone?: () => void;
}

function ColorMenu({
  label,
  icon: Icon,
  value,
  colors = COLORS,
  onSelect,
  noneLabel,
  onNone,
}: ColorMenuProps) {
  const current = value?.toUpperCase() ?? null;
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label={label} className="relative">
        <Icon />
        <span
          aria-hidden="true"
          className="absolute inset-x-1.5 bottom-1 h-0.5 rounded-full border border-border"
          style={{ backgroundColor: value ?? "transparent" }}
        />
      </ToolbarMenuTrigger>
      <DropdownMenuContent aria-label={label} className="w-auto">
        {onNone && (
          <>
            <DropdownMenuItem onClick={onNone}>
              <BanIcon />
              {noneLabel}
            </DropdownMenuItem>
            <DropdownMenuSeparator />
          </>
        )}
        <div className="grid grid-cols-5 gap-1.5 p-1">
          {colors.map((color) => (
            <DropdownMenuItem
              key={color.value}
              aria-label={color.name}
              title={color.name}
              className="size-6 justify-center rounded-full p-0 ring-1 ring-foreground/10 transition-transform duration-150 ease-out ring-inset hover:scale-[1.08] focus-visible:ring-2 focus-visible:ring-ring active:scale-95 motion-reduce:transition-none"
              style={{ backgroundColor: color.value }}
              onClick={() => onSelect(color.value)}
            >
              {current === color.value && (
                <CheckIcon
                  className={cn(
                    "size-3.5",
                    getIsLight(color.value) ? "text-black" : "text-white",
                  )}
                />
              )}
            </DropdownMenuItem>
          ))}
        </div>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

function getIsLight(hex: string): boolean {
  const value = Number.parseInt(hex.slice(1), 16);
  const r = (value >> 16) & 255;
  const g = (value >> 8) & 255;
  const b = value & 255;
  return r * 0.299 + g * 0.587 + b * 0.114 > 160;
}

function FontSelect({
  value,
  onChange,
}: {
  value: string | null;
  onChange: (fontFamily: string) => void;
}) {
  const { presentation, revision } = usePresentation();
  // Listing the deck's fonts reads every slide, so only while the list is open:
  // a drag or an edit would otherwise rescan the deck on every commit.
  const [open, setOpen] = React.useState(false);
  const fonts = React.useMemo(
    () => (open && presentation ? getPresentationFonts(presentation) : null),
    // oxlint-disable-next-line react-hooks/exhaustive-deps -- edits mutate the deck in place; revision is the change signal
    [open, presentation, revision],
  );
  const deckFonts = [
    fonts?.theme.heading,
    fonts?.theme.body,
    ...(fonts?.embedded ?? []),
    ...(fonts?.used ?? []),
  ]
    .filter((font): font is string => Boolean(font))
    .filter((font, index, all) => all.indexOf(font) === index);
  const otherFonts = COMMON_FONTS.filter((font) => !deckFonts.includes(font));

  return (
    <Select
      modal={false}
      open={open}
      onOpenChange={setOpen}
      value={value ?? ""}
      onValueChange={(next) => next && onChange(String(next))}
    >
      <Tooltip>
        <TooltipTrigger
          render={
            <ToolbarButton
              render={
                <SelectTrigger
                  size="sm"
                  aria-label="Font"
                  className="h-7 w-32 border-transparent bg-transparent text-xs hover:bg-accent dark:bg-transparent dark:hover:bg-accent"
                >
                  <SelectValue className="min-w-0">
                    <span className="truncate">{value ?? ""}</span>
                  </SelectValue>
                </SelectTrigger>
              }
            />
          }
        />
        <TooltipContent>{value ? `Font: ${value}` : "Font"}</TooltipContent>
      </Tooltip>
      <SelectContent
        alignItemWithTrigger={false}
        align="start"
        className="w-56"
      >
        {deckFonts.length > 0 && (
          <SelectGroup>
            <SelectLabel>In this presentation</SelectLabel>
            {deckFonts.map((font) => (
              <FontItem key={font} font={font} />
            ))}
          </SelectGroup>
        )}
        <SelectGroup>
          <SelectLabel>Other fonts</SelectLabel>
          {otherFonts.map((font) => (
            <FontItem key={font} font={font} />
          ))}
        </SelectGroup>
      </SelectContent>
    </Select>
  );
}

function FontItem({ font }: { font: string }) {
  return (
    <SelectItem
      value={font}
      title={font}
      // Lets the item text shrink so a long name truncates.
      className="*:first:min-w-0 *:first:shrink"
      style={{ fontFamily: font }}
    >
      <span className="truncate">{font}</span>
    </SelectItem>
  );
}

function useOverflowEdges(
  ref: React.RefObject<HTMLElement | null>,
  isPaused: boolean,
) {
  const [edges, setEdges] = React.useState({ start: false, end: false });

  React.useEffect(() => {
    const element = ref.current;
    if (!element || isPaused) return;
    function update() {
      if (!element) return;
      const start = element.scrollLeft > 1;
      const end =
        element.scrollLeft + element.clientWidth < element.scrollWidth - 1;
      setEdges((previous) =>
        previous.start === start && previous.end === end
          ? previous
          : { start, end },
      );
    }
    update();
    const observer = new ResizeObserver(update);
    observer.observe(element);
    for (const child of element.children) observer.observe(child);
    const mutations = new MutationObserver(update);
    mutations.observe(element, { childList: true });
    element.addEventListener("scroll", update, { passive: true });
    return () => {
      observer.disconnect();
      mutations.disconnect();
      element.removeEventListener("scroll", update);
    };
  }, [ref, isPaused]);

  return edges;
}

function FontSizeControl({
  value,
  onChange,
}: {
  value: number | null;
  onChange: (fontSize: number) => void;
}) {
  const [draft, setDraft] = React.useState<string | null>(null);
  const clamp = (size: number) =>
    Math.min(MAX_FONT_SIZE, Math.max(MIN_FONT_SIZE, size));

  function commit() {
    if (draft === null) return;
    const size = Number.parseFloat(draft);
    setDraft(null);
    if (Number.isFinite(size) && size !== value)
      onChange(clamp(Math.round(size)));
  }

  return (
    <div className="flex items-center">
      <ToolbarIconButton
        label="Decrease font size"
        disabled={value !== null && value <= MIN_FONT_SIZE}
        onClick={() => onChange(clamp((value ?? 18) - 1))}
      >
        <MinusIcon />
      </ToolbarIconButton>
      <Tooltip>
        <TooltipTrigger
          render={
            <ToolbarInput
              aria-label="Font size"
              inputMode="numeric"
              value={draft ?? (value === null ? "" : String(value))}
              className="h-7 w-9 rounded-md bg-transparent text-center text-xs tabular-nums outline-none hover:bg-accent focus-visible:ring-3 focus-visible:ring-ring/50"
              onChange={(event) =>
                setDraft(event.target.value.replace(/[^\d.]/g, ""))
              }
              onFocus={(event) => event.target.select()}
              onBlur={commit}
              onKeyDown={(event) => {
                if (event.key === "Enter") {
                  event.preventDefault();
                  commit();
                } else if (event.key === "Escape") {
                  setDraft(null);
                }
              }}
            />
          }
        />
        <TooltipContent>Font size</TooltipContent>
      </Tooltip>
      <ToolbarIconButton
        label="Increase font size"
        disabled={value !== null && value >= MAX_FONT_SIZE}
        onClick={() => onChange(clamp((value ?? 18) + 1))}
      >
        <PlusIcon />
      </ToolbarIconButton>
    </div>
  );
}

interface ShapeColorMenusProps {
  store: PresentationStore;
  slideId: string;
  nodes: UseSelectionResult["nodes"];
}

function ShapeColorMenus({ store, slideId, nodes }: ShapeColorMenusProps) {
  const shapes = nodes.filter((node) => node.nodeType === "shape");

  function editAll(operations: EditOperation[]) {
    run(() =>
      store.edit(
        operations.length === 1 ? operations[0] : { type: "batch", operations },
      ),
    );
  }

  return (
    <>
      {shapes.length > 0 && (
        <ColorMenu
          label="Fill"
          icon={PaintBucketIcon}
          onSelect={(color) =>
            editAll(
              shapes.map((node) => ({
                type: "setSolidFill",
                slideId,
                nodeId: node.id,
                color,
              })),
            )
          }
        />
      )}
      <ColorMenu
        label="Outline"
        icon={PencilLineIcon}
        onSelect={(color) =>
          editAll(
            nodes.map((node) => ({
              type: "setOutline",
              slideId,
              nodeId: node.id,
              color,
              width: 1.5,
            })),
          )
        }
        noneLabel="No outline"
        onNone={() =>
          editAll(
            nodes.map((node) => ({
              type: "setOutline",
              slideId,
              nodeId: node.id,
              color: null,
            })),
          )
        }
      />
    </>
  );
}

interface EditorToolbarProps {
  store: PresentationStore;
  onOpen: () => void;
}

function EditorToolbar({ store, onOpen }: EditorToolbarProps) {
  const { status } = usePresentation();
  const { slideId } = useSlide();
  const actions = useSlideActions(store);
  const { canUndo, canRedo, isDirty, undo, redo } = useHistory();
  const {
    mode,
    nodes,
    textStyle,
    select,
    setTextStyle,
    setParagraphStyle,
    changeIndent,
    textBoxStyle,
    setTextBoxStyle,
    drawTool,
    startDrawing,
    insertTable,
    cell,
    cellRange,
    changeTable,
    setTableCellStyle,
    duplicate,
    remove,
    reorder,
    canGroup,
    group,
    canUngroup,
    ungroup,
  } = useSelection();
  const imageInputRef = React.useRef<HTMLInputElement>(null);
  const rowRef = React.useRef<HTMLDivElement>(null);
  const [isExpanded, setIsExpanded] = React.useState(false);
  const overflow = useOverflowEdges(rowRef, isExpanded);

  React.useEffect(() => {
    if (!isExpanded) return;
    function onPointerDown(event: PointerEvent) {
      const isOnDeck =
        event.target instanceof Element &&
        event.target.closest("[data-slot=presentation]");
      if (isOnDeck) setIsExpanded(false);
    }
    document.addEventListener("pointerdown", onPointerDown);
    return () => document.removeEventListener("pointerdown", onPointerDown);
  }, [isExpanded]);

  React.useEffect(() => {
    function onKeyDown(event: KeyboardEvent) {
      if (event.key !== "F10" || !event.altKey) return;
      event.preventDefault();
      rowRef.current
        ?.querySelector<HTMLElement>("button:not([disabled])")
        ?.focus();
    }
    document.addEventListener("keydown", onKeyDown);
    return () => document.removeEventListener("keydown", onKeyDown);
  }, []);

  const isReady = status === "ready" && slideId != null;
  const hasText = textStyle != null;
  const table =
    nodes.length === 1 && nodes[0].nodeType === "table" ? nodes[0] : null;
  const outlined = nodes.filter(
    (node) => node.nodeType === "shape" || node.nodeType === "picture",
  );

  function onFormat(style: TextStyle) {
    run(() => setTextStyle(style));
  }

  async function onImageChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file || !slideId) return;
    const { createdNodeIds } = await store.edit({
      type: "addImage",
      slideId,
      data: new Uint8Array(await file.arrayBuffer()),
      contentType: file.type,
      name: file.name,
    });
    if (createdNodeIds) select(createdNodeIds);
  }

  async function onExport() {
    const bytes = await store.save();
    const url = URL.createObjectURL(
      new Blob([bytes.slice().buffer], { type: PPTX_MIME_TYPE }),
    );
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = "edited.pptx";
    anchor.click();
    URL.revokeObjectURL(url);
  }

  return (
    <TooltipProvider delay={400}>
      <PresentationControls
        render={
          <Toolbar
            aria-label="Edit presentation"
            className="relative flex-nowrap border-b p-1.5"
            onKeyDown={(event) => {
              // Escape in a menu bubbles here through the portal.
              if (
                event.key === "Escape" &&
                event.currentTarget.contains(event.target as Node)
              )
                setIsExpanded(false);
            }}
          />
        }
      >
        {/* One scrolling row, so the contextual tools never push the slide down. Expanded, it wraps over the slide. */}
        <div
          ref={rowRef}
          data-overflow-start={overflow.start ? "" : undefined}
          data-overflow-end={overflow.end ? "" : undefined}
          className={cn(
            "flex items-center gap-0.5 *:shrink-0",
            isExpanded
              ? "absolute inset-x-0 top-0 z-30 flex-wrap border-b bg-background p-1.5 pr-10 shadow-md [&>[role=separator]]:hidden"
              : "-m-0.75 no-scrollbar min-w-0 flex-1 overflow-x-auto p-0.75 data-overflow-end:mask-r-from-[calc(100%-2rem)] data-overflow-start:mask-l-from-[calc(100%-2rem)]",
          )}
        >
          <ToolbarIconButton label="Open presentation" onClick={onOpen}>
            <FolderOpenIcon />
          </ToolbarIconButton>
          <ToolbarIconButton
            label={isDirty ? "Export (unsaved changes)" : "Export"}
            disabled={!isReady}
            className="relative"
            onClick={() => run(onExport)}
          >
            <DownloadIcon />
            {isDirty && (
              <span className="absolute top-1 right-1 size-1.5 rounded-full bg-primary">
                <span className="sr-only"> (unsaved changes)</span>
              </span>
            )}
          </ToolbarIconButton>
          <ToolbarSeparator />

          <ToolbarIconButton
            label="Undo"
            shortcut={["mod", "Z"]}
            disabled={!canUndo || status === "loading"}
            onClick={() =>
              undo().catch((error) => onHistoryError("undo", error))
            }
          >
            <Undo2Icon />
          </ToolbarIconButton>
          <ToolbarIconButton
            label="Redo"
            shortcut={["mod", "shift", "Z"]}
            disabled={!canRedo || status === "loading"}
            onClick={() =>
              redo().catch((error) => onHistoryError("redo", error))
            }
          >
            <Redo2Icon />
          </ToolbarIconButton>
          <ToolbarSeparator />
          <ToolbarButton
            disabled={!isReady}
            render={
              <PresentationZoomSelect
                aria-label="Zoom"
                disabled={!isReady}
                className="h-7 border-transparent bg-transparent hover:bg-accent dark:bg-transparent dark:hover:bg-accent"
              />
            }
          />
          <ToolbarSeparator />

          <ToolbarIconButton
            label="New slide"
            disabled={!isReady}
            onClick={() => run(() => actions.add(slideId ?? undefined))}
          >
            <PlusIcon />
          </ToolbarIconButton>
          <ToolbarIconButton
            label="Text box"
            disabled={!isReady}
            pressed={drawTool?.type === "textBox"}
            onClick={() =>
              startDrawing(
                drawTool?.type === "textBox" ? null : { type: "textBox" },
              )
            }
          >
            <TypeIcon />
          </ToolbarIconButton>
          <ShapeMenu
            disabled={!isReady}
            active={drawTool?.type === "shape"}
            onSelect={(geometry) => startDrawing({ type: "shape", geometry })}
          />
          <TableMenu
            disabled={!isReady}
            onSelect={(rows, columns) => run(() => insertTable(rows, columns))}
          />
          <ToolbarIconButton
            label="Image"
            disabled={!isReady}
            onClick={() => imageInputRef.current?.click()}
          >
            <ImageIcon />
          </ToolbarIconButton>
          <input
            ref={imageInputRef}
            type="file"
            accept="image/png,image/jpeg,image/gif"
            hidden
            onChange={(event) => run(() => onImageChange(event))}
          />

          {isReady && nodes.length === 0 && (
            <>
              <ToolbarSeparator />
              <ColorMenu
                label="Background"
                icon={PaintBucketIcon}
                onSelect={(color) =>
                  run(() =>
                    store.edit({ type: "setSlideBackground", slideId, color }),
                  )
                }
                noneLabel="Reset to layout"
                onNone={() =>
                  run(() =>
                    store.edit({
                      type: "setSlideBackground",
                      slideId,
                      color: null,
                    }),
                  )
                }
              />
            </>
          )}

          {slideId && outlined.length > 0 && mode !== "text" && (
            <>
              <ToolbarSeparator />
              <ShapeColorMenus
                store={store}
                slideId={slideId}
                nodes={outlined}
              />
            </>
          )}

          {hasText && (
            <>
              <ToolbarSeparator />
              <FontSelect
                value={textStyle.fontFamily ?? null}
                onChange={(fontFamily) => onFormat({ fontFamily })}
              />
              <FontSizeControl
                value={textStyle.fontSize}
                onChange={(fontSize) => onFormat({ fontSize })}
              />
              <ToolbarSeparator />
              {TEXT_TOGGLES.map(({ key, label, icon: Icon }) => (
                <ToolbarIconButton
                  key={key}
                  label={label}
                  pressed={textStyle[key]}
                  onClick={() => onFormat({ [key]: !textStyle[key] })}
                >
                  <Icon />
                </ToolbarIconButton>
              ))}
              <ColorMenu
                label="Text color"
                icon={BaselineIcon}
                value={textStyle.color}
                onSelect={(color) => onFormat({ color })}
              />
              <ColorMenu
                label="Highlight color"
                icon={HighlighterIcon}
                value={textStyle.highlight}
                colors={HIGHLIGHT_COLORS}
                onSelect={(highlight) => onFormat({ highlight })}
                noneLabel="No highlight"
                onNone={() => onFormat({ highlight: null })}
              />
              <LinkMenu
                value={textStyle.link}
                onChange={(link) => onFormat({ link })}
              />
              <AlignMenu
                value={textStyle.align}
                onSelect={(align) => run(() => setParagraphStyle({ align }))}
              />
              <ToolbarSeparator />
              {LISTS.map(({ list, label, shortcut, icon: Icon }) => (
                <ToolbarIconButton
                  key={list}
                  label={label}
                  shortcut={shortcut}
                  pressed={textStyle.list === list}
                  onClick={() =>
                    run(() =>
                      setParagraphStyle({
                        list: textStyle.list === list ? "none" : list,
                      }),
                    )
                  }
                >
                  <Icon />
                </ToolbarIconButton>
              ))}
              <ToolbarIconButton
                label="Decrease indent"
                shortcut={["shift", "Tab"]}
                disabled={textStyle.level === 0}
                onClick={() => run(() => changeIndent(-1))}
              >
                <ListIndentDecreaseIcon />
              </ToolbarIconButton>
              <ToolbarIconButton
                label="Increase indent"
                shortcut={["Tab"]}
                disabled={textStyle.level === MAX_LEVEL}
                onClick={() => run(() => changeIndent(1))}
              >
                <ListIndentIncreaseIcon />
              </ToolbarIconButton>
              <SpacingMenu
                value={textStyle}
                onSelect={(style) => run(() => setParagraphStyle(style))}
              />
              {textBoxStyle && (
                <TextBoxMenu
                  value={textBoxStyle}
                  onSelect={(style) => run(() => setTextBoxStyle(style))}
                />
              )}
            </>
          )}

          {table && (
            <>
              <ToolbarSeparator />
              <ColorMenu
                label="Cell fill"
                icon={PaintBucketIcon}
                onSelect={(fill) => run(() => setTableCellStyle({ fill }))}
                noneLabel="No fill"
                onNone={() => run(() => setTableCellStyle({ fill: null }))}
              />
              <ColorMenu
                label="Border color"
                icon={PencilLineIcon}
                onSelect={(color) =>
                  run(() => setTableCellStyle({ borders: { color } }))
                }
                noneLabel="No borders"
                onNone={() => run(() => setTableCellStyle({ borders: null }))}
              />
              <CellAlignMenu
                onSelect={(verticalAlign) =>
                  run(() => setTableCellStyle({ verticalAlign }))
                }
              />
              <TableEditMenu
                hasCell={cell !== null}
                canMerge={cellRange !== null}
                canSplit={getCanSplitCell(nodes, cell)}
                headerRow={getIsOn(table.properties?.attr("firstRow"))}
                bandedRows={getIsOn(table.properties?.attr("bandRow"))}
                onSelect={(change) => run(() => changeTable(change))}
                onOptionsChange={(options) =>
                  run(() =>
                    store.edit({
                      type: "setTableOptions",
                      slideId: slideId!,
                      nodeId: table.id,
                      options,
                    }),
                  )
                }
              />
            </>
          )}

          {nodes.length > 0 && mode !== "text" && (
            <>
              <ToolbarSeparator />
              <DropdownMenu modal={false}>
                <ToolbarMenuTrigger label="Arrange" chevron>
                  <LayersIcon />
                </ToolbarMenuTrigger>
                <DropdownMenuContent aria-label="Arrange" className="w-48">
                  {ARRANGE.map(({ order, label, shortcut }) => (
                    <DropdownMenuItem
                      key={order}
                      onClick={() => run(() => reorder(order))}
                    >
                      {label}
                      <DropdownMenuShortcut>
                        <Shortcut keys={shortcut} />
                      </DropdownMenuShortcut>
                    </DropdownMenuItem>
                  ))}
                  <DropdownMenuSeparator />
                  <DropdownMenuItem
                    disabled={!canGroup}
                    onClick={() => run(group)}
                  >
                    Group
                    <DropdownMenuShortcut>
                      <Shortcut keys={["mod", "G"]} />
                    </DropdownMenuShortcut>
                  </DropdownMenuItem>
                  <DropdownMenuItem
                    disabled={!canUngroup}
                    onClick={() => run(ungroup)}
                  >
                    Ungroup
                    <DropdownMenuShortcut>
                      <Shortcut keys={["mod", "shift", "G"]} />
                    </DropdownMenuShortcut>
                  </DropdownMenuItem>
                  <DropdownMenuSeparator />
                  <DropdownMenuItem onClick={() => run(duplicate)}>
                    Duplicate
                    <DropdownMenuShortcut>
                      <Shortcut keys={["mod", "D"]} />
                    </DropdownMenuShortcut>
                  </DropdownMenuItem>
                  <DropdownMenuItem
                    variant="destructive"
                    onClick={() => runDelete(remove)}
                  >
                    Delete
                    <DropdownMenuShortcut>
                      <Shortcut keys={["Delete"]} />
                    </DropdownMenuShortcut>
                  </DropdownMenuItem>
                </DropdownMenuContent>
              </DropdownMenu>
            </>
          )}
        </div>
        {(isExpanded || overflow.start || overflow.end) && (
          <ToolbarIconButton
            label={isExpanded ? "Fewer tools" : "More tools"}
            aria-expanded={isExpanded}
            className="z-30 ml-auto shrink-0"
            onClick={() => setIsExpanded((expanded) => !expanded)}
          >
            <ChevronDownIcon className={cn(isExpanded && "rotate-180")} />
          </ToolbarIconButton>
        )}
      </PresentationControls>
    </TooltipProvider>
  );
}

const SHAPES = [
  { geometry: "rect", label: "Rectangle" },
  { geometry: "roundRect", label: "Rounded rectangle" },
  { geometry: "ellipse", label: "Oval" },
  { geometry: "triangle", label: "Triangle" },
  { geometry: "rtTriangle", label: "Right triangle" },
  { geometry: "diamond", label: "Diamond" },
  { geometry: "pentagon", label: "Pentagon" },
  { geometry: "hexagon", label: "Hexagon" },
  { geometry: "star5", label: "Star" },
  { geometry: "heart", label: "Heart" },
  { geometry: "chevron", label: "Chevron" },
  { geometry: "wedgeRoundRectCallout", label: "Callout" },
  { geometry: "rightArrow", label: "Right arrow" },
  { geometry: "leftArrow", label: "Left arrow" },
  { geometry: "upArrow", label: "Up arrow" },
  { geometry: "downArrow", label: "Down arrow" },
];

const SHAPE_PREVIEW_SIZE = 18;

function ShapeMenu({
  disabled,
  active,
  onSelect,
}: {
  disabled: boolean;
  active: boolean;
  onSelect: (geometry: string) => void;
}) {
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label="Shape" disabled={disabled} active={active}>
        <ShapesIcon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent
        aria-label="Shape"
        // The armed slide takes focus, so Escape disarms it.
        finalFocus={() =>
          active
            ? document.querySelector<HTMLElement>(
                "[data-slot=presentation-editor] [data-presentation-selection]",
              )
            : true
        }
        className="w-auto"
      >
        <div className="grid grid-cols-4 gap-0.5">
          {SHAPES.map(({ geometry, label }) => (
            <DropdownMenuItem
              key={geometry}
              aria-label={label}
              title={label}
              className="size-8 justify-center p-0"
              onClick={() => onSelect(geometry)}
            >
              <svg
                aria-hidden="true"
                viewBox={`-1 -1 ${SHAPE_PREVIEW_SIZE + 2} ${SHAPE_PREVIEW_SIZE + 2}`}
                className="size-4.5 overflow-visible"
              >
                <path
                  d={getPresetShapePath(
                    geometry,
                    SHAPE_PREVIEW_SIZE,
                    SHAPE_PREVIEW_SIZE,
                  )}
                  fill="none"
                  stroke="currentColor"
                  strokeWidth={1.5}
                  strokeLinejoin="round"
                />
              </svg>
            </DropdownMenuItem>
          ))}
        </div>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

const TABLE_PICKER_ROWS = 6;
const TABLE_PICKER_COLUMNS = 8;

function TableMenu({
  disabled,
  onSelect,
}: {
  disabled: boolean;
  onSelect: (rows: number, columns: number) => void;
}) {
  const [size, setSize] = React.useState({ rows: 1, columns: 1 });
  return (
    <DropdownMenu
      modal={false}
      onOpenChange={(open) => {
        if (open) setSize({ rows: 1, columns: 1 });
      }}
    >
      <ToolbarMenuTrigger label="Table" disabled={disabled}>
        <TableIcon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent aria-label="Table" className="w-auto">
        <div
          className="grid gap-0.5"
          style={{
            gridTemplateColumns: `repeat(${TABLE_PICKER_COLUMNS}, minmax(0, 1fr))`,
          }}
        >
          {Array.from(
            { length: TABLE_PICKER_ROWS * TABLE_PICKER_COLUMNS },
            (_, index) => {
              const rows = Math.floor(index / TABLE_PICKER_COLUMNS) + 1;
              const columns = (index % TABLE_PICKER_COLUMNS) + 1;
              const isInside = rows <= size.rows && columns <= size.columns;
              return (
                <DropdownMenuItem
                  key={index}
                  aria-label={`${rows} by ${columns} table`}
                  data-inside={isInside ? "" : undefined}
                  className="size-4 rounded-[3px] border p-0 data-highlighted:bg-transparent data-inside:border-primary data-inside:bg-primary/15"
                  onPointerEnter={() => setSize({ rows, columns })}
                  onFocus={() => setSize({ rows, columns })}
                  onClick={() => onSelect(rows, columns)}
                />
              );
            },
          )}
        </div>
        <div className="pt-1.5 text-center text-xs text-muted-foreground tabular-nums">
          {size.rows} × {size.columns}
        </div>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

function TableEditMenu({
  hasCell,
  canMerge,
  canSplit,
  headerRow,
  bandedRows,
  onSelect,
  onOptionsChange,
}: {
  hasCell: boolean;
  canMerge: boolean;
  canSplit: boolean;
  headerRow: boolean;
  bandedRows: boolean;
  onSelect: (change: TableChange) => void;
  onOptionsChange: (options: TableOptions) => void;
}) {
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label="Edit table" chevron>
        <Grid2x2PlusIcon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent aria-label="Edit table" className="w-48">
        {TABLE_INSERTS.map(({ change, label, icon: Icon }) => (
          <DropdownMenuItem
            key={label}
            disabled={!hasCell}
            onClick={() => onSelect(change)}
          >
            <Icon />
            {label}
          </DropdownMenuItem>
        ))}
        <DropdownMenuSeparator />
        <DropdownMenuItem
          disabled={!canMerge}
          onClick={() => onSelect({ type: "mergeCells" })}
        >
          <TableCellsMergeIcon />
          Merge cells
        </DropdownMenuItem>
        <DropdownMenuItem
          disabled={!canSplit}
          onClick={() => onSelect({ type: "splitCell" })}
        >
          <TableCellsSplitIcon />
          Unmerge cells
        </DropdownMenuItem>
        <DropdownMenuSeparator />
        {TABLE_DELETES.map(({ change, label }) => (
          <DropdownMenuItem
            key={label}
            variant="destructive"
            disabled={!hasCell}
            onClick={() => onSelect(change)}
          >
            <Trash2Icon />
            {label}
          </DropdownMenuItem>
        ))}
        <DropdownMenuSeparator />
        <DropdownMenuCheckboxItem
          checked={headerRow}
          onCheckedChange={(checked) => onOptionsChange({ headerRow: checked })}
        >
          Header row
        </DropdownMenuCheckboxItem>
        <DropdownMenuCheckboxItem
          checked={bandedRows}
          onCheckedChange={(checked) =>
            onOptionsChange({ bandedRows: checked })
          }
        >
          Banded rows
        </DropdownMenuCheckboxItem>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

const VERTICAL_ALIGNMENTS = [
  { align: "top", label: "Top", icon: AlignVerticalJustifyStartIcon },
  { align: "middle", label: "Middle", icon: AlignVerticalJustifyCenterIcon },
  { align: "bottom", label: "Bottom", icon: AlignVerticalJustifyEndIcon },
] as const satisfies readonly {
  align: TextVerticalAlign;
  label: string;
  icon: React.ElementType;
}[];

function CellAlignMenu({
  onSelect,
}: {
  onSelect: (align: TableCellVerticalAlign) => void;
}) {
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label="Vertical align" chevron>
        <AlignVerticalJustifyCenterIcon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent aria-label="Vertical align" className="w-36">
        {VERTICAL_ALIGNMENTS.map(({ align, label, icon: Icon }) => (
          <DropdownMenuItem key={align} onClick={() => onSelect(align)}>
            <Icon />
            {label}
          </DropdownMenuItem>
        ))}
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

function AlignMenu({
  value,
  onSelect,
}: {
  value: ParagraphAlign | null;
  onSelect: (align: ParagraphAlign) => void;
}) {
  const current =
    ALIGNMENTS.find(({ align }) => align === value) ?? ALIGNMENTS[0];
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label="Align" chevron>
        <current.icon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent aria-label="Align" className="w-40">
        <DropdownMenuRadioGroup
          value={value ?? ""}
          onValueChange={(align) => onSelect(align as ParagraphAlign)}
        >
          {ALIGNMENTS.map(({ align, label, icon: Icon }) => (
            <DropdownMenuRadioItem key={align} value={align}>
              <Icon />
              {label}
            </DropdownMenuRadioItem>
          ))}
        </DropdownMenuRadioGroup>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

function SpacingMenu({
  value,
  onSelect,
}: {
  value: ActiveTextStyle;
  onSelect: (style: ParagraphStyle) => void;
}) {
  const current =
    value.lineSpacing === null ? null : Number(value.lineSpacing.toFixed(2));
  const spacings =
    current === null || LINE_SPACINGS.includes(current)
      ? LINE_SPACINGS
      : [...LINE_SPACINGS, current].sort((a, b) => a - b);
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label="Line and paragraph spacing" chevron>
        <ListChevronsUpDownIcon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent
        aria-label="Line and paragraph spacing"
        className="w-52"
      >
        <DropdownMenuRadioGroup
          value={current ?? ""}
          onValueChange={(lineSpacing) =>
            onSelect({ lineSpacing: Number(lineSpacing) })
          }
        >
          <DropdownMenuLabel>Line spacing</DropdownMenuLabel>
          {spacings.map((spacing) => (
            <DropdownMenuRadioItem key={spacing} value={spacing}>
              {spacing}
            </DropdownMenuRadioItem>
          ))}
        </DropdownMenuRadioGroup>
        <DropdownMenuSeparator />
        <DropdownMenuGroup>
          <DropdownMenuLabel>Paragraph spacing</DropdownMenuLabel>
          <DropdownMenuCheckboxItem
            checked={(value.spaceBefore ?? 0) > 0}
            onCheckedChange={(isOn) =>
              onSelect({ spaceBefore: isOn ? PARAGRAPH_SPACING : 0 })
            }
          >
            Space before
          </DropdownMenuCheckboxItem>
          <DropdownMenuCheckboxItem
            checked={(value.spaceAfter ?? 0) > 0}
            onCheckedChange={(isOn) =>
              onSelect({ spaceAfter: isOn ? PARAGRAPH_SPACING : 0 })
            }
          >
            Space after
          </DropdownMenuCheckboxItem>
        </DropdownMenuGroup>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

const AUTOFITS = [
  { autofit: "none", label: "Do not autofit" },
  { autofit: "shrink", label: "Shrink text on overflow" },
  { autofit: "resize", label: "Resize shape to fit text" },
] as const satisfies readonly { autofit: TextAutofit; label: string }[];

function TextBoxMenu({
  value,
  onSelect,
}: {
  value: ActiveTextBoxStyle;
  onSelect: (style: TextBoxStyle) => void;
}) {
  const current =
    VERTICAL_ALIGNMENTS.find(({ align }) => align === value.verticalAlign) ??
    VERTICAL_ALIGNMENTS[0];
  return (
    <DropdownMenu modal={false}>
      <ToolbarMenuTrigger label="Vertical align and autofit" chevron>
        <current.icon />
      </ToolbarMenuTrigger>
      <DropdownMenuContent
        aria-label="Vertical align and autofit"
        className="w-56"
      >
        <DropdownMenuRadioGroup
          value={value.verticalAlign ?? ""}
          onValueChange={(verticalAlign) =>
            onSelect({ verticalAlign: verticalAlign as TextVerticalAlign })
          }
        >
          <DropdownMenuLabel>Vertical align</DropdownMenuLabel>
          {VERTICAL_ALIGNMENTS.map(({ align, label, icon: Icon }) => (
            <DropdownMenuRadioItem key={align} value={align}>
              <Icon />
              {label}
            </DropdownMenuRadioItem>
          ))}
        </DropdownMenuRadioGroup>
        <DropdownMenuSeparator />
        <DropdownMenuRadioGroup
          value={value.autofit ?? ""}
          onValueChange={(autofit) =>
            onSelect({ autofit: autofit as TextAutofit })
          }
        >
          <DropdownMenuLabel>Autofit</DropdownMenuLabel>
          {AUTOFITS.map(({ autofit, label }) => (
            <DropdownMenuRadioItem key={autofit} value={autofit}>
              {label}
            </DropdownMenuRadioItem>
          ))}
        </DropdownMenuRadioGroup>
      </DropdownMenuContent>
    </DropdownMenu>
  );
}

// Completes what people type, such as "example.com" or "hi@example.com".
function toLink(text: string): string | null {
  const address = text.trim();
  if (/^(?!https?:)[a-z][a-z\d+.-]*:\/\//i.test(address)) return null;
  const link = /^(https?:|mailto:)/i.test(address)
    ? address
    : /^[^\s@/]+@[^\s@/]+$/.test(address)
      ? `mailto:${address}`
      : `https://${address}`;
  if (!address || /\s/.test(address) || !URL.canParse(link)) return null;
  return link;
}

function LinkMenu({
  value,
  onChange,
}: {
  value: string | null;
  onChange: (link: string | null) => void;
}) {
  const [isOpen, setIsOpen] = React.useState(false);
  const [text, setText] = React.useState("");
  const [isInvalid, setIsInvalid] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const inputId = React.useId();

  function onOpenChange(open: boolean) {
    setIsOpen(open);
    if (!open || isOpen) return;
    const short = value?.replace(/^mailto:/, "") ?? "";
    setText(value && toLink(short) !== value ? value : short);
    setIsInvalid(false);
  }

  const onOpenChangeRef = React.useRef(onOpenChange);
  React.useEffect(() => {
    onOpenChangeRef.current = onOpenChange;
  });

  React.useEffect(() => {
    // Captured, since the site opens its search with the same keys.
    function onKeyDown(event: KeyboardEvent) {
      if (event.key.toLowerCase() !== "k" || event.shiftKey || event.altKey)
        return;
      if (!event.ctrlKey && !event.metaKey) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      onOpenChangeRef.current(true);
    }
    window.addEventListener("keydown", onKeyDown, true);
    return () => window.removeEventListener("keydown", onKeyDown, true);
  }, []);

  function change(link: string | null) {
    // The edited text takes focus back only when no field holds it.
    inputRef.current?.blur();
    setIsOpen(false);
    onChange(link);
  }

  function onSubmit(event: React.FormEvent) {
    event.preventDefault();
    const link = toLink(text);
    if (link) change(link);
    else setIsInvalid(true);
  }

  return (
    <Popover open={isOpen} onOpenChange={onOpenChange}>
      <Tooltip>
        <TooltipTrigger
          render={
            <PopoverTrigger
              render={
                <ToolbarButton
                  aria-label="Link"
                  aria-pressed={value !== null}
                  render={
                    <Button
                      variant={value !== null ? "secondary" : "ghost"}
                      size="icon-sm"
                    />
                  }
                />
              }
            />
          }
        >
          <LinkIcon />
        </TooltipTrigger>
        <TooltipContent>
          Link
          <Shortcut keys={["mod", "K"]} className="ml-1.5" />
        </TooltipContent>
      </Tooltip>
      <PopoverContent
        align="start"
        aria-label="Link"
        initialFocus={inputRef}
        finalFocus={() =>
          document.querySelector<HTMLElement>(
            "[data-slot=presentation] [contenteditable]:not([contenteditable=false])",
          ) ?? true
        }
      >
        <form className="flex flex-col gap-2" onSubmit={onSubmit}>
          <label htmlFor={inputId} className="font-medium">
            Web or email address
          </label>
          <Input
            ref={inputRef}
            id={inputId}
            inputMode="url"
            autoComplete="off"
            placeholder="https://example.com"
            value={text}
            aria-invalid={isInvalid}
            aria-describedby={isInvalid ? `${inputId}-error` : undefined}
            onChange={(event) => {
              setText(event.target.value);
              setIsInvalid(false);
            }}
          />
          {isInvalid && (
            <p id={`${inputId}-error`} className="text-xs text-destructive">
              Enter an address such as https://example.com.
            </p>
          )}
          <div className="flex justify-end gap-2">
            <Button
              type="button"
              variant="ghost"
              size="sm"
              onClick={() => change(null)}
            >
              Remove link
            </Button>
            <Button type="submit" size="sm">
              Apply
            </Button>
          </div>
        </form>
      </PopoverContent>
    </Popover>
  );
}

interface SortableThumbnailListProps {
  store: PresentationStore;
  initialFocus?: () => boolean;
}

function SortableThumbnailList({
  store,
  initialFocus,
}: SortableThumbnailListProps) {
  const { presentation } = usePresentation();
  const slideOrder =
    presentation?.slides.map((slide) => slide.id).join("\u0000") ?? "";
  const slideIds = React.useMemo(
    () => (slideOrder ? slideOrder.split("\u0000") : []),
    [slideOrder],
  );
  const actions = useSlideActions(store);
  const [menuSlideId, setMenuSlideId] = React.useState<string | null>(null);
  const [isMenuOpen, setIsMenuOpen] = React.useState(false);
  const menuItemRef = React.useRef<HTMLElement | null>(null);

  // `store.edit()` is async, so without this the strip would snap back to the old
  // order for a frame between the pointer release and the edit landing.
  const [pendingIds, setPendingIds] = React.useState<string[] | null>(null);
  const orderedIds = pendingIds ?? slideIds;

  const [draggedId, setDraggedId] = React.useState<string | null>(null);

  // Pointer only, so keyboard drag can't conflict with ArrowUp/Down roving focus.
  const sensors = useSensors(
    useSensor(PointerSensor, {
      activationConstraint: { distance: 4 },
    }),
  );

  async function onDragEnd(event: DragEndEvent) {
    const { active, over } = event;
    setDraggedId(null);
    if (!over || active.id === over.id) return;

    const slideId = String(active.id);
    const toIndex = orderedIds.indexOf(String(over.id));
    if (toIndex === -1) return;

    const fromIndex = orderedIds.indexOf(slideId);
    if (fromIndex === -1) return;

    const next = [...orderedIds];
    next.splice(fromIndex, 1);
    next.splice(toIndex, 0, slideId);
    setPendingIds(next);

    try {
      await store.edit({ type: "moveSlide", slideId, toIndex });
    } finally {
      setPendingIds(null);
    }
  }

  const list = (
    <DndContext
      sensors={sensors}
      collisionDetection={closestCenter}
      modifiers={[restrictToVerticalAxis, restrictToFirstScrollableAncestor]}
      onDragStart={({ active }: DragStartEvent) =>
        setDraggedId(String(active.id))
      }
      onDragCancel={() => setDraggedId(null)}
      onDragEnd={onDragEnd}
    >
      <SortableContext
        items={orderedIds}
        strategy={verticalListSortingStrategy}
      >
        <PresentationThumbnailList className="p-2" initialFocus={initialFocus}>
          {() => (
            <>
              {orderedIds.map((slideId) => (
                <SortableThumbnailItem
                  key={slideId}
                  slideId={slideId}
                  actions={actions}
                  isMenuOpen={isMenuOpen && slideId === menuSlideId}
                />
              ))}
              <DragOverlay dropAnimation={DROP_ANIMATION}>
                {draggedId ? (
                  <PresentationThumbnailItem
                    decorative
                    slideId={draggedId}
                    className="h-full cursor-grabbing bg-background shadow-lg"
                  >
                    <PresentationThumbnailItemNumber />
                    <PresentationThumbnailItemPreview />
                  </PresentationThumbnailItem>
                ) : null}
              </DragOverlay>
            </>
          )}
        </PresentationThumbnailList>
      </SortableContext>
    </DndContext>
  );

  return (
    <ContextMenu
      onOpenChange={(open, { event, reason }) => {
        if (open && event.type === "touchstart") ignoreLift(event.target);
        setIsMenuOpen(open);
        if (open && !isMenuOpen) {
          // Like PowerPoint, right-clicking a thumbnail selects it, and it
          // keeps focus once the menu closes.
          const item = (event.target as Element).closest<HTMLElement>(
            "[role=option]",
          );
          item?.focus();
          menuItemRef.current = item;
          setMenuSlideId(item?.dataset.slideId ?? null);
        }
        // The click outside moves focus itself; returning it first would flash the ring.
        if (reason === "outside-press") menuItemRef.current = null;
      }}
    >
      <ContextMenuTrigger className="contents">{list}</ContextMenuTrigger>
      <SlideMenuContent
        slideId={menuSlideId}
        actions={actions}
        finalFocus={() => menuItemRef.current ?? false}
        onAction={() => {
          menuItemRef.current = null;
        }}
      />
    </ContextMenu>
  );
}

interface SlideActions {
  add: (afterSlideId?: string) => Promise<void>;
  duplicate: (slideId: string) => Promise<void>;
  remove: (slideId: string) => Promise<void>;
  move: (slideId: string, to: SlideMove) => Promise<void>;
  setLayout: (slideId: string, layoutId: string) => Promise<void>;
  canMove: (slideId: string, to: SlideMove) => boolean;
  canRemove: boolean;
}

type SlideMove = "up" | "down" | "start" | "end";

function focusActiveThumbnail(activeElement = document.activeElement) {
  requestAnimationFrame(() => {
    const hasFocusMoved =
      document.activeElement !== activeElement &&
      document.activeElement !== document.body;
    if (hasFocusMoved) return;
    const thumbnail = document.querySelector<HTMLElement>(
      "[data-slot=presentation-editor] [role=option][aria-selected=true]",
    );
    if (!thumbnail?.closest("[inert]")) {
      thumbnail?.focus();
      return;
    }
    // On narrow screens the closed list can't take focus, so the slide does,
    // unless a toolbar button still has it.
    if (document.activeElement?.closest("[role=toolbar]")) return;
    document
      .querySelector<HTMLElement>(
        "[data-slot=presentation-editor] [data-presentation-selection]",
      )
      ?.focus({ preventScroll: true });
  });
}

function useSlideActions(store: PresentationStore): SlideActions {
  const { presentation } = usePresentation();
  const canRemove = (presentation?.slides.length ?? 0) > 1;

  return React.useMemo(() => {
    // Slide order once every queued move lands. Each move's index is computed when
    // the key is pressed, so a press during an earlier move has to start from here.
    const pending: { order: string[] | null; moves: number } = {
      order: null,
      moves: 0,
    };

    function getSlideCount() {
      return store.getState().presentation?.slides.length ?? 0;
    }

    function getSlideIndex(slideId: string) {
      return pending.order
        ? pending.order.indexOf(slideId)
        : store.getSlideIndex(slideId);
    }

    function targetIndex(slideId: string, to: SlideMove) {
      if (to === "up") return getSlideIndex(slideId) - 1;
      if (to === "down") return getSlideIndex(slideId) + 1;
      return to === "start" ? 0 : getSlideCount() - 1;
    }

    async function goToCreated(edit: Promise<{ createdSlideId?: string }>) {
      const { createdSlideId } = await edit;
      if (!createdSlideId) return;
      store.goTo(createdSlideId);
      focusActiveThumbnail();
    }

    return {
      add: (afterSlideId) =>
        goToCreated(store.edit({ type: "addSlide", afterSlideId })),
      duplicate: (slideId) =>
        goToCreated(store.edit({ type: "duplicateSlide", slideId })),
      async remove(slideId) {
        const { activeElement } = document;
        await store.edit({ type: "deleteSlide", slideId });
        focusActiveThumbnail(activeElement);
      },
      async move(slideId, to) {
        const toIndex = targetIndex(slideId, to);
        const order =
          pending.order ??
          store.getState().presentation?.slides.map((slide) => slide.id) ??
          [];
        pending.order = order.filter((id) => id !== slideId);
        pending.order.splice(toIndex, 0, slideId);
        pending.moves += 1;
        try {
          await store.edit({ type: "moveSlide", slideId, toIndex });
        } finally {
          pending.moves -= 1;
          if (pending.moves === 0) pending.order = null;
        }
        focusActiveThumbnail();
      },
      async setLayout(slideId, layoutId) {
        const { activeElement } = document;
        await store.edit({ type: "setSlideLayout", slideId, layoutId });
        focusActiveThumbnail(activeElement);
      },
      canMove(slideId, to) {
        const index = targetIndex(slideId, to);
        return (
          index >= 0 &&
          index < getSlideCount() &&
          index !== getSlideIndex(slideId)
        );
      },
      canRemove,
    };
  }, [store, canRemove]);
}

function onThumbnailKeyDown(
  event: React.KeyboardEvent<HTMLElement>,
  slideId: string,
  actions: SlideActions,
) {
  const mod = event.metaKey || event.ctrlKey;
  let action: (() => Promise<void>) | null = null;
  if ((event.key === "Delete" || event.key === "Backspace") && !mod) {
    if (actions.canRemove) action = () => actions.remove(slideId);
  } else if (
    event.ctrlKey &&
    !event.metaKey &&
    event.key.toLowerCase() === "m"
  ) {
    // Ctrl on every platform: ⌘M minimizes the window on macOS.
    action = () => actions.add(slideId);
  } else if (mod && event.key.toLowerCase() === "d") {
    action = () => actions.duplicate(slideId);
  } else if (mod && (event.key === "ArrowUp" || event.key === "ArrowDown")) {
    const up = event.key === "ArrowUp";
    const to = event.shiftKey ? (up ? "start" : "end") : up ? "up" : "down";
    if (actions.canMove(slideId, to)) action = () => actions.move(slideId, to);
  }
  if (!action) return;
  event.preventDefault();
  run(action);
}

interface SlideMenuContentProps {
  slideId: string | null;
  actions: SlideActions;
  onAction: () => void;
}

function SlideMenuContent({
  slideId,
  actions,
  onAction,
  ...props
}: SlideMenuContentProps & React.ComponentProps<typeof ContextMenuContent>) {
  const isMobile = useIsMobile();

  function runAction(action: () => Promise<unknown>) {
    onAction();
    run(action);
  }

  return (
    <ContextMenuContent
      aria-label="Slide"
      className="w-44 pointer-coarse:**:[[role=menuitem]]:min-h-11"
      {...props}
    >
      <ContextMenuItem
        onClick={() => runAction(() => actions.add(slideId ?? undefined))}
      >
        <PlusIcon />
        New slide
      </ContextMenuItem>
      {slideId && (
        <>
          <ContextMenuItem
            onClick={() => runAction(() => actions.duplicate(slideId))}
          >
            <CopyPlusIcon />
            Duplicate slide
          </ContextMenuItem>
          <ContextMenuSub>
            <ContextMenuSubTrigger>
              <LayoutTemplateIcon />
              Layout
            </ContextMenuSubTrigger>
            <ContextMenuSubContent
              aria-label="Layout"
              side={isMobile ? "bottom" : "right"}
              className="w-104 max-w-(--available-width) p-2"
            >
              <SlideLayoutGrid
                slideId={slideId}
                onSelect={(layoutId) =>
                  runAction(() => actions.setLayout(slideId, layoutId))
                }
              />
            </ContextMenuSubContent>
          </ContextMenuSub>
          <ContextMenuSeparator />
          <ContextMenuItem
            variant="destructive"
            disabled={!actions.canRemove}
            onClick={() => runAction(() => actions.remove(slideId))}
          >
            <Trash2Icon />
            Delete slide
          </ContextMenuItem>
        </>
      )}
    </ContextMenuContent>
  );
}

interface SlideLayoutGridProps {
  slideId: string;
  onSelect: (layoutId: string) => void;
}

function SlideLayoutGrid({ slideId, onSelect }: SlideLayoutGridProps) {
  const { presentation } = usePresentation();
  if (!presentation) return null;

  const currentLayoutId = presentation.slides.find(
    (slide) => slide.id === slideId,
  )?.layoutIndex;

  return getLayoutGroups(presentation).map((group) => (
    <ContextMenuRadioGroup
      key={group.id}
      value={currentLayoutId}
      className="not-first:mt-2"
    >
      <ContextMenuLabel>{group.name ?? "Layouts"}</ContextMenuLabel>
      <div className="grid grid-cols-3 gap-1">
        {group.layouts.map((layout) => (
          <SlideLayoutItem
            key={layout.id}
            layout={layout}
            onSelect={onSelect}
          />
        ))}
      </div>
    </ContextMenuRadioGroup>
  ));
}

interface SlideLayoutItemProps {
  layout: PresentationLayout;
  onSelect: (layoutId: string) => void;
}

function SlideLayoutItem({ layout, onSelect }: SlideLayoutItemProps) {
  return (
    <ContextMenuRadioItem
      value={layout.id}
      label={layout.name}
      closeOnClick
      title={layout.name}
      // The item's icon sizing would otherwise shrink the preview's shape SVGs.
      className="group/layout flex-col items-stretch gap-1 p-1.5 *:first:top-auto *:first:bottom-1.5 [&_[data-presentation-layout-preview]_svg:not([class*='size-'])]:size-auto"
      onClick={() => onSelect(layout.id)}
    >
      <PresentationLayoutPreview
        layoutId={layout.id}
        className="ring-1 ring-border group-data-checked/layout:ring-2 group-data-checked/layout:ring-primary"
      />
      <span className="line-clamp-2 pr-5 text-xs leading-tight">
        {layout.name}
      </span>
    </ContextMenuRadioItem>
  );
}

function FloatingToolbar({ store }: { store: PresentationStore }) {
  const { slideId } = useSlide();
  const {
    mode,
    nodes,
    anchor,
    drawTool,
    isMultiSelect,
    textStyle,
    setTextStyle,
    setParagraphStyle,
  } = useSelection();
  const isTextMode = mode === "text";
  const outlined = isTextMode
    ? []
    : nodes.filter(
        (node) => node.nodeType === "shape" || node.nodeType === "picture",
      );
  const hasShapeTools = outlined.length > 0;
  const isOpen =
    anchor !== null &&
    drawTool === null &&
    // It would cover the shapes left to tap.
    !isMultiSelect &&
    (mode === "selected" || isTextMode) &&
    (hasShapeTools || textStyle !== null);

  return (
    <PresentationControls className="contents">
      <Popover open={isOpen}>
        <PopoverContent
          anchor={anchor}
          side="top"
          align="start"
          // Clears the rotate handle, which sits 20px above the selection.
          sideOffset={24}
          collisionPadding={8}
          initialFocus={false}
          finalFocus={false}
          // Shown on every selection, so it appears without animating.
          className="w-auto p-1 data-open:animate-none data-closed:animate-none"
        >
          <TooltipProvider delay={400}>
            <Toolbar aria-label="Format selection" className="flex-nowrap">
              {slideId && hasShapeTools && (
                <ShapeColorMenus
                  store={store}
                  slideId={slideId}
                  nodes={outlined}
                />
              )}
              {textStyle && (
                <>
                  {hasShapeTools && <ToolbarSeparator />}
                  {TEXT_TOGGLES.slice(0, 3).map(
                    ({ key, label, icon: Icon }) => (
                      <ToolbarIconButton
                        key={key}
                        label={label}
                        pressed={textStyle[key]}
                        onClick={() =>
                          run(() => setTextStyle({ [key]: !textStyle[key] }))
                        }
                      >
                        <Icon />
                      </ToolbarIconButton>
                    ),
                  )}
                  <ColorMenu
                    label="Text color"
                    icon={BaselineIcon}
                    value={textStyle.color}
                    onSelect={(color) => run(() => setTextStyle({ color }))}
                  />
                  <AlignMenu
                    value={textStyle.align}
                    onSelect={(align) =>
                      run(() => setParagraphStyle({ align }))
                    }
                  />
                </>
              )}
            </Toolbar>
          </TooltipProvider>
        </PopoverContent>
      </Popover>
    </PresentationControls>
  );
}

function CopyErrors() {
  const { presentation } = usePresentation();
  const { slideId } = useSlide();
  const { mode, nodes } = useSelection();

  React.useEffect(() => {
    if (!presentation || !slideId || mode === "text") return;
    const deck = presentation;
    const copiedSlideId = slideId;

    async function onCopy(event: ClipboardEvent) {
      // The selection prevents the default only for the objects it copies.
      if (!event.defaultPrevented || nodes.length === 0) return;
      const { omittedNodeIds } = await copyNodes(
        deck,
        copiedSlideId,
        nodes.map((node) => node.id),
      );
      if (omittedNodeIds.length === 0) return;
      const objects =
        nodes.length === 1
          ? "this object"
          : `${omittedNodeIds.length} of ${nodes.length} objects`;
      toast.error(`Couldn't ${event.type} ${objects}`, {
        description:
          "Some objects, like videos and links to other slides, can't be copied.",
      });
    }

    function onClipboardEvent(event: ClipboardEvent) {
      run(() => onCopy(event));
    }

    // On the window, so the selection's own handlers on the document run first.
    window.addEventListener("copy", onClipboardEvent);
    window.addEventListener("cut", onClipboardEvent);
    return () => {
      window.removeEventListener("copy", onClipboardEvent);
      window.removeEventListener("cut", onClipboardEvent);
    };
  }, [presentation, slideId, mode, nodes]);

  return null;
}

// Below the slide rather than over it, so no shape hides behind it at any zoom.
function MultiSelectBar() {
  const {
    nodes,
    isMultiSelect,
    setMultiSelect,
    canGroup,
    group,
    duplicate,
    remove,
  } = useSelection();
  if (!isMultiSelect) return null;

  const isEmpty = nodes.length === 0;
  const buttonClassName =
    "any-pointer-coarse:h-11 any-pointer-coarse:min-w-11 any-pointer-coarse:px-2 sm:any-pointer-coarse:px-3 any-pointer-coarse:text-sm";

  return (
    <PresentationControls
      render={
        <Toolbar
          aria-label="Selected shapes"
          className="flex-nowrap justify-end border-t p-1.5"
          onKeyDown={(event) => {
            if (event.key === "Escape") setMultiSelect(false);
          }}
        />
      }
    >
      <span className="mr-auto truncate pl-2 text-sm tabular-nums max-[22rem]:pl-1 max-[22rem]:text-xs">
        {`${nodes.length} selected`}
      </span>
      <ToolbarButton
        disabled={!canGroup}
        onClick={() => run(group)}
        render={
          <Button variant="ghost" size="sm" className={buttonClassName} />
        }
      >
        Group
      </ToolbarButton>
      <ToolbarButton
        disabled={isEmpty}
        onClick={() => run(duplicate)}
        render={
          <Button variant="ghost" size="sm" className={buttonClassName} />
        }
      >
        Duplicate
      </ToolbarButton>
      <ToolbarButton
        disabled={isEmpty}
        onClick={() => runDelete(remove)}
        render={
          <Button
            variant="ghost"
            size="sm"
            className={cn(
              buttonClassName,
              "text-destructive hover:text-destructive",
            )}
          />
        }
      >
        Delete
      </ToolbarButton>
      <ToolbarButton
        onClick={() => setMultiSelect(false)}
        render={<Button size="sm" className={buttonClassName} />}
      >
        Done
      </ToolbarButton>
    </PresentationControls>
  );
}

// The menu can shift under the holding finger to fit the screen, and lifting
// it would then click the item there.
function ignoreLift(target: EventTarget | null) {
  const controller = new AbortController();
  const { signal } = controller;
  target?.addEventListener(
    "touchend",
    (event) => {
      event.preventDefault();
      controller.abort();
    },
    { signal, passive: false },
  );
  target?.addEventListener("touchcancel", () => controller.abort(), { signal });
}

interface CanvasContextMenuProps {
  store: PresentationStore;
  children: React.ReactNode;
}

function CanvasContextMenu({ store, children }: CanvasContextMenuProps) {
  const { slideId } = useSlide();
  const {
    mode,
    nodes,
    cell,
    cellRange,
    editText,
    changeTable,
    duplicate,
    remove,
    reorder,
    canGroup,
    group,
    canUngroup,
    ungroup,
    anchor,
    textStyle,
    isMultiSelect,
    setMultiSelect,
  } = useSelection();
  const actions = useSlideActions(store);
  const returnFocusRef = React.useRef<HTMLElement | null>(null);
  const isOpenRef = React.useRef(false);
  // Fixed when the menu opens, so it can't swap menus while closing.
  const [isShapeMenu, setIsShapeMenu] = React.useState(false);
  const [isTextMenu, setIsTextMenu] = React.useState(false);
  const [isTableMenu, setIsTableMenu] = React.useState(false);
  const [isMultiSelectMenu, setIsMultiSelectMenu] = React.useState(false);
  const textNode =
    nodes.length === 1 &&
    ((nodes[0]?.nodeType === "shape" && nodes[0].textBody) ||
      nodes[0]?.nodeType === "table")
      ? nodes[0]
      : null;

  return (
    <ContextMenu
      // A long press can open the menu without a `contextmenu` event, or with
      // one and then again from the menu's own timer.
      onOpenChange={(open, { event, cancel }) => {
        // A slow drag also counts as a long press until the finger is well away.
        const isDragging =
          mode === "move" ||
          // The box shows only once the finger has moved; the mode starts on press.
          (isMultiSelect &&
            document.querySelector("[data-presentation-marquee]") !== null);
        if (open && isDragging) {
          cancel();
          return;
        }
        if (open && event.type === "touchstart") ignoreLift(event.target);
        const wasOpen = isOpenRef.current;
        isOpenRef.current = open;
        if (!open || wasOpen) return;
        setIsShapeMenu(nodes.length > 0 || mode === "text");
        setIsTextMenu(mode === "text");
        setIsTableMenu(cell !== null);
        setIsMultiSelectMenu(isMultiSelect);
        // Text being edited gets its caret back; otherwise the overlay, for shortcuts.
        const overlay =
          mode === "text"
            ? null
            : (event.target as Element).closest<HTMLElement>(
                "[data-presentation-selection]",
              );
        returnFocusRef.current =
          overlay ??
          (document.activeElement instanceof HTMLElement
            ? document.activeElement
            : null);
      }}
    >
      <ContextMenuTrigger
        className="contents"
        onContextMenu={(event) => {
          const { nativeEvent } = event;
          const isPointer =
            event.button === 2 ||
            event.ctrlKey ||
            (nativeEvent instanceof PointerEvent &&
              nativeEvent.pointerType !== "" &&
              nativeEvent.pointerType !== "mouse");
          const view = event.currentTarget
            .querySelector("[data-slot=presentation-viewport]")
            ?.getBoundingClientRect();
          // From the keyboard, the event is at the middle of the slide, which has focus.
          if (!anchor || !view || mode === "text" || isPointer) return;
          event.preventBaseUIHandler();
          event.preventDefault();
          const { x, y, width, height } = anchor.getBoundingClientRect();
          event.target.dispatchEvent(
            new MouseEvent("contextmenu", {
              bubbles: true,
              cancelable: true,
              button: 2,
              clientX: Math.min(Math.max(x + width / 2, view.left), view.right),
              clientY: Math.min(
                Math.max(y + height / 2, view.top),
                view.bottom,
              ),
            }),
          );
        }}
      >
        {children}
      </ContextMenuTrigger>
      {isShapeMenu ? (
        <ContextMenuContent
          data-presentation-controls=""
          // Pressing outside only closes the menu, keeping the selection and text editing.
          portalProps={{ render: <div data-presentation-controls="" /> }}
          aria-label="Shape"
          className={cn(
            "pointer-coarse:**:[[role=menuitem]]:min-h-11",
            isTableMenu ? "w-48" : "w-44",
          )}
          // An edit can replace the text the menu opened on; the editor refocuses it then.
          finalFocus={() =>
            returnFocusRef.current?.isConnected &&
            (returnFocusRef.current.isContentEditable ||
              returnFocusRef.current.hasAttribute(
                "data-presentation-selection",
              ))
              ? returnFocusRef.current
              : false
          }
        >
          {textNode && !isTextMenu && (
            <ContextMenuItem
              disabled={textStyle === null}
              onClick={() => {
                returnFocusRef.current = null;
                editText(textNode.id);
              }}
            >
              <TypeIcon />
              Edit text
            </ContextMenuItem>
          )}
          {isTableMenu && (
            <>
              {TABLE_INSERTS.map(({ change, label, icon: Icon }) => (
                <ContextMenuItem
                  key={label}
                  onClick={() => run(() => changeTable(change))}
                >
                  <Icon />
                  {label}
                </ContextMenuItem>
              ))}
              {cellRange && (
                <ContextMenuItem
                  onClick={() => run(() => changeTable({ type: "mergeCells" }))}
                >
                  <TableCellsMergeIcon />
                  Merge cells
                </ContextMenuItem>
              )}
              {getCanSplitCell(nodes, cell) && (
                <ContextMenuItem
                  onClick={() => run(() => changeTable({ type: "splitCell" }))}
                >
                  <TableCellsSplitIcon />
                  Unmerge cells
                </ContextMenuItem>
              )}
              {TABLE_DELETES.map(({ change, label }) => (
                <ContextMenuItem
                  key={label}
                  onClick={() => run(() => changeTable(change))}
                >
                  <Trash2Icon />
                  {label}
                </ContextMenuItem>
              ))}
              <ContextMenuSeparator />
            </>
          )}
          {!isMultiSelectMenu && (
            <ContextMenuItem
              onClick={() => {
                const overlay = anchor?.contextElement;
                if (overlay instanceof HTMLElement)
                  returnFocusRef.current = overlay;
                setMultiSelect(true);
              }}
            >
              <SquareDashedMousePointerIcon />
              Select multiple
            </ContextMenuItem>
          )}
          <ContextMenuItem onClick={() => run(duplicate)}>
            <CopyPlusIcon />
            Duplicate
          </ContextMenuItem>
          <ContextMenuSub>
            <ContextMenuSubTrigger>
              <LayersIcon />
              Order
            </ContextMenuSubTrigger>
            <ContextMenuSubContent
              data-presentation-controls=""
              className="w-44 pointer-coarse:**:[[role=menuitem]]:min-h-11"
            >
              {ARRANGE.map(({ order, label }) => (
                <ContextMenuItem
                  key={order}
                  onClick={() => run(() => reorder(order))}
                >
                  {label}
                </ContextMenuItem>
              ))}
            </ContextMenuSubContent>
          </ContextMenuSub>
          {canGroup && (
            <ContextMenuItem onClick={() => run(group)}>
              <GroupIcon />
              Group
            </ContextMenuItem>
          )}
          {canUngroup && (
            <ContextMenuItem onClick={() => run(ungroup)}>
              <UngroupIcon />
              Ungroup
            </ContextMenuItem>
          )}
          <ContextMenuSeparator />
          <ContextMenuItem
            variant="destructive"
            onClick={() => runDelete(remove)}
          >
            <Trash2Icon />
            Delete
          </ContextMenuItem>
        </ContextMenuContent>
      ) : (
        <SlideMenuContent
          slideId={slideId}
          actions={actions}
          finalFocus={() => returnFocusRef.current ?? false}
          onAction={() => {
            returnFocusRef.current = null;
          }}
        />
      )}
    </ContextMenu>
  );
}

interface SortableThumbnailItemProps {
  slideId: string;
  actions: SlideActions;
  isMenuOpen: boolean;
}

const SortableThumbnailItem = React.memo(function SortableThumbnailItem({
  slideId,
  actions,
  isMenuOpen,
}: SortableThumbnailItemProps) {
  const {
    attributes,
    listeners,
    setNodeRef,
    transform,
    transition,
    isDragging,
  } = useSortable({
    id: slideId,
  });

  // dnd-kit sets role="button" and tabIndex={0}; both would override what the
  // list needs, replacing the `option` role and putting every thumbnail in the
  // tab order instead of the one roving tab stop.
  const { role: _role, tabIndex: _tabIndex, ...dragAttributes } = attributes;

  return (
    <PresentationThumbnailItem
      slideId={slideId}
      ref={setNodeRef}
      style={{ transform: CSS.Transform.toString(transform), transition }}
      // While dragging, the overlay carries the thumbnail and the list keeps only its slot.
      // The menu takes focus while open, so the ring stays on the slide it acts on.
      className={cn(isDragging && "opacity-30", isMenuOpen && "ring-ring")}
      onSelect={(event) => {
        // Pressing a thumbnail focuses it, and focus navigates. Suppress that
        // while dragging so the deck does not jump mid-gesture.
        if (isDragging) event.preventDefault();
      }}
      onKeyDown={(event) => onThumbnailKeyDown(event, slideId, actions)}
      {...dragAttributes}
      {...listeners}
    >
      <PresentationThumbnailItemNumber />
      <PresentationThumbnailItemPreview />
    </PresentationThumbnailItem>
  );
});
