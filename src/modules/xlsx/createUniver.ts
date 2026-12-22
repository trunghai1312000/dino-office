/// Local replacement for `createUniver` from `@univerjs/presets` (ported from GenOffice).
///
/// The `@univerjs/presets` meta-package transitively pulls proprietary `@univerjs-pro/*`
/// packages. We depend strictly on the individual free Apache-2.0 `@univerjs/preset-sheets-*`
/// packages with official offline `vi-VN` locale packs bundled inside the lazy XLSX chunk.
import {
  LocaleType,
  LogLevel,
  Univer,
  mergeLocales,
  type DependencyOverride,
  type ILocales,
  type IUniverConfig,
  type Plugin,
  type PluginCtor,
} from "@univerjs/core";
import { FUniver } from "@univerjs/core/lib/facade";
import { greenTheme } from "@univerjs/themes";

import { UniverSheetsConditionalFormattingPreset } from "@univerjs/preset-sheets-conditional-formatting";
import "@univerjs/preset-sheets-conditional-formatting/lib/index.css";
import UniverPresetSheetsConditionalFormattingViVN from "@univerjs/preset-sheets-conditional-formatting/locales/vi-VN";

import { UniverSheetsCorePreset } from "@univerjs/preset-sheets-core";
import "@univerjs/preset-sheets-core/lib/index.css";
import UniverPresetSheetsCoreViVN from "@univerjs/preset-sheets-core/locales/vi-VN";

import { UniverSheetsDataValidationPreset } from "@univerjs/preset-sheets-data-validation";
import "@univerjs/preset-sheets-data-validation/lib/index.css";
import UniverPresetSheetsDataValidationViVN from "@univerjs/preset-sheets-data-validation/locales/vi-VN";

import { UniverSheetsDrawingPreset } from "@univerjs/preset-sheets-drawing";
import "@univerjs/preset-sheets-drawing/lib/index.css";
import UniverPresetSheetsDrawingViVN from "@univerjs/preset-sheets-drawing/locales/vi-VN";

import { UniverSheetsFilterPreset } from "@univerjs/preset-sheets-filter";
import "@univerjs/preset-sheets-filter/lib/index.css";
import UniverPresetSheetsFilterViVN from "@univerjs/preset-sheets-filter/locales/vi-VN";

import { UniverSheetsFindReplacePreset } from "@univerjs/preset-sheets-find-replace";
import "@univerjs/preset-sheets-find-replace/lib/index.css";
import UniverPresetSheetsFindReplaceViVN from "@univerjs/preset-sheets-find-replace/locales/vi-VN";

import { UniverSheetsNotePreset } from "@univerjs/preset-sheets-note";
import "@univerjs/preset-sheets-note/lib/index.css";
import UniverPresetSheetsNoteViVN from "@univerjs/preset-sheets-note/locales/vi-VN";

import { UniverSheetsSortPreset } from "@univerjs/preset-sheets-sort";
import "@univerjs/preset-sheets-sort/lib/index.css";
import UniverPresetSheetsSortViVN from "@univerjs/preset-sheets-sort/locales/vi-VN";

import { UniverSheetsTablePreset } from "@univerjs/preset-sheets-table";
import "@univerjs/preset-sheets-table/lib/index.css";
import UniverPresetSheetsTableViVN from "@univerjs/preset-sheets-table/locales/vi-VN";

type PluginEntry =
  | PluginCtor<Plugin>
  | [PluginCtor<Plugin>, ConstructorParameters<PluginCtor<Plugin>>[0]];

export interface IPreset {
  plugins: PluginEntry[];
}

export interface CreateUniverOptions extends Partial<IUniverConfig> {
  presets: Array<IPreset | [IPreset, { lazy?: boolean }]>;
  plugins?: PluginEntry[];
  override?: DependencyOverride;
}

export interface UniverSheetsRuntime {
  univer: Univer;
  univerAPI: FUniver;
}

export function createUniver(options: CreateUniverOptions): UniverSheetsRuntime {
  const { presets, plugins, override = [], ...univerConfig } = options;
  const univer = new Univer({ logLevel: LogLevel.WARN, ...univerConfig, override });

  const registry = new Map<
    string,
    { plugin: PluginCtor<Plugin>; options: unknown }
  >();
  for (const entry of presets) {
    const preset = Array.isArray(entry) ? entry[0] : entry;
    for (const pluginEntry of preset.plugins) {
      const [plugin, pluginOptions] = Array.isArray(pluginEntry)
        ? pluginEntry
        : [pluginEntry, undefined];
      registry.delete(plugin.pluginName);
      registry.set(plugin.pluginName, { plugin, options: pluginOptions });
    }
  }
  for (const pluginEntry of plugins ?? []) {
    const [plugin, pluginOptions] = Array.isArray(pluginEntry)
      ? pluginEntry
      : [pluginEntry, undefined];
    if (registry.has(plugin.pluginName)) {
      throw new Error(
        `Plugin ${plugin.pluginName} already registered by presets or other ways!`
      );
    }
    registry.set(plugin.pluginName, { plugin, options: pluginOptions });
  }
  for (const { plugin, options: pluginOptions } of registry.values()) {
    univer.registerPlugin(plugin, pluginOptions);
  }

  return { univer, univerAPI: FUniver.newAPI(univer) };
}

type LocalePack = Record<string, unknown>;

function buildVietnamesePatch(basePack: LocalePack): LocalePack {
  const ns = (name: string) => (basePack[name] ?? {}) as Record<string, unknown>;
  const info = (name: string) => (ns(name).info ?? {}) as Record<string, string>;
  const title = info("sheets-numfmt-ui").forceStringInfo ?? "Số được lưu dưới dạng văn bản";
  const message =
    "Giá trị trong ô này đang được lưu dưới dạng văn bản — sẽ không được tính là số trong công thức.";
  return {
    "sheets-ui": {
      ...ns("sheets-ui"),
      info: {
        ...info("sheets-ui"),
        error: title,
        forceStringInfo: message,
      },
    },
    "sheets-numfmt-ui": {
      ...ns("sheets-numfmt-ui"),
      info: {
        ...info("sheets-numfmt-ui"),
        error: title,
        forceStringInfo: message,
      },
    },
  };
}

export function bootUniverSheets(container: HTMLElement): UniverSheetsRuntime {
  const mergedVi = mergeLocales(
    UniverPresetSheetsCoreViVN,
    UniverPresetSheetsConditionalFormattingViVN,
    UniverPresetSheetsDataValidationViVN,
    UniverPresetSheetsDrawingViVN,
    UniverPresetSheetsFilterViVN,
    UniverPresetSheetsFindReplaceViVN,
    UniverPresetSheetsNoteViVN,
    UniverPresetSheetsSortViVN,
    UniverPresetSheetsTableViVN
  ) as LocalePack;

  const viLocalePack = mergeLocales(
    mergedVi,
    buildVietnamesePatch(mergedVi)
  ) as unknown as ILocales[LocaleType];

  return createUniver({
    theme: greenTheme,
    darkMode: false,
    locale: LocaleType.VI_VN,
    locales: {
      [LocaleType.VI_VN]: viLocalePack,
    },
    presets: [
      UniverSheetsCorePreset({
        container,
        header: true,
        toolbar: false,
        contextMenu: true,
        formulaBar: true,
        footer: {
          sheetBar: true,
          statisticBar: true,
          menus: true,
          zoomSlider: true,
        },
        statusBarStatistic: true,
        sheets: {
          isRowStylePrecedeColumnStyle: true,
        },
      }),
      UniverSheetsDrawingPreset(),
      UniverSheetsConditionalFormattingPreset(),
      UniverSheetsDataValidationPreset(),
      UniverSheetsFilterPreset(),
      UniverSheetsFindReplacePreset(),
      UniverSheetsNotePreset(),
      UniverSheetsSortPreset(),
      UniverSheetsTablePreset(),
    ],
  });
}
