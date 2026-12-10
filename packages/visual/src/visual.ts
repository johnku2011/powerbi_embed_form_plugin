"use strict";

import "./../style/visual.less";
import React from "react";
import { createRoot, type Root } from "react-dom/client";
import powerbi from "powerbi-visuals-api";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;

import { VisualFormattingSettingsModel } from "./settings";
import { extractVisualBindings } from "./dataExtractor";
import { EasyFormApp } from "./components/EasyFormApp";

export class Visual implements IVisual {
  private root: Root;
  private formattingSettings: VisualFormattingSettingsModel;
  private formattingSettingsService: FormattingSettingsService;

  constructor(options: VisualConstructorOptions) {
    this.formattingSettingsService = new FormattingSettingsService();
    this.formattingSettings = new VisualFormattingSettingsModel();
    const mountNode = document.createElement("div");
    mountNode.className = "ef-root";
    options.element.appendChild(mountNode);
    this.root = createRoot(mountNode);
  }

  public update(options: VisualUpdateOptions): void {
    const dataView = options.dataViews?.[0];
    this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(
      VisualFormattingSettingsModel,
      dataView
    );

    const bindings = extractVisualBindings(
      dataView,
      this.formattingSettings.getConnectionConfig()
    );

    this.root.render(
      React.createElement(EasyFormApp, {
        bindings,
        headerTitle: this.formattingSettings.appearanceCard.headerTitle.value,
        submitButtonLabel: this.formattingSettings.appearanceCard.submitButtonLabel.value,
        showContextBanner: this.formattingSettings.appearanceCard.showContextBanner.value,
      })
    );
  }

  public getFormattingModel(): powerbi.visuals.FormattingModel {
    return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
  }

  public destroy(): void {
    this.root.unmount();
  }
}
