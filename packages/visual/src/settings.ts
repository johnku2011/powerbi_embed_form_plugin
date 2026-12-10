import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import type { FormMode } from "@easyform/shared";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

class ConnectionCardSettings extends FormattingSettingsCard {
  ignoreRls = new formattingSettings.ToggleSwitch({
    name: "ignoreRls",
    displayName: "Ignore RLS (Standalone Test Mode)",
    value: true,
  });

  apiBaseUrl = new formattingSettings.TextInput({
    name: "apiBaseUrl",
    displayName: "API Base URL (HTTPS)",
    value: "https://localhost:8443",
    placeholder: "https://easyform-api.corp.local:8443",
  });

  fallbackListUrl = new formattingSettings.TextInput({
    name: "fallbackListUrl",
    displayName: "SharePoint List URL",
    value: "https://contoso.sharepoint.com/sites/fin/Lists/BudgetFeedback",
    placeholder: "https://contoso.sharepoint.com/sites/team/Lists/Feedback",
  });

  recordKeyField = new formattingSettings.TextInput({
    name: "recordKeyField",
    displayName: "SharePoint Record Key Column",
    value: "RecordKey",
    placeholder: "RecordKey",
  });

  formMode = new formattingSettings.ItemDropdown({
    name: "formMode",
    displayName: "Submit Mode",
    items: [
      { value: "auto", displayName: "Auto (Create or Update)" },
      { value: "create", displayName: "Create New Only" },
      { value: "update", displayName: "Update Existing Only" },
    ],
    value: { value: "auto", displayName: "Auto (Create or Update)" },
  });

  name: string = "connection";
  displayName: string = "Easyform API & SharePoint";
  slices: Array<FormattingSettingsSlice> = [
    this.ignoreRls,
    this.apiBaseUrl,
    this.fallbackListUrl,
    this.recordKeyField,
    this.formMode,
  ];
}

class AppearanceCardSettings extends FormattingSettingsCard {
  headerTitle = new formattingSettings.TextInput({
    name: "headerTitle",
    displayName: "Custom Form Title",
    value: "",
    placeholder: "Leave blank to use SharePoint List title",
  });

  submitButtonLabel = new formattingSettings.TextInput({
    name: "submitButtonLabel",
    displayName: "Submit Button Label",
    value: "Submit Response",
    placeholder: "Submit Response",
  });

  showContextBanner = new formattingSettings.ToggleSwitch({
    name: "showContextBanner",
    displayName: "Show RLS Context Banner",
    value: true,
  });

  name: string = "appearance";
  displayName: string = "Form Appearance";
  slices: Array<FormattingSettingsSlice> = [
    this.headerTitle,
    this.submitButtonLabel,
    this.showContextBanner,
  ];
}

export class VisualFormattingSettingsModel extends FormattingSettingsModel {
  connectionCard = new ConnectionCardSettings();
  appearanceCard = new AppearanceCardSettings();
  cards = [this.connectionCard, this.appearanceCard];

  public getConnectionConfig(): {
    ignoreRls: boolean;
    apiBaseUrl: string;
    fallbackListUrl: string;
    recordKeyField: string;
    formMode: FormMode;
  } {
    const modeVal = String(this.connectionCard.formMode.value?.value ?? "auto");
    const formMode: FormMode =
      modeVal === "create" || modeVal === "update" ? modeVal : "auto";
    return {
      ignoreRls: Boolean(this.connectionCard.ignoreRls.value),
      apiBaseUrl: this.connectionCard.apiBaseUrl.value ?? "",
      fallbackListUrl: this.connectionCard.fallbackListUrl.value ?? "",
      recordKeyField: this.connectionCard.recordKeyField.value || "RecordKey",
      formMode,
    };
  }
}
