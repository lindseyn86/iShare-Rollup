import { IFilePickerResult } from "@pnp/spfx-property-controls/lib/PropertyFieldFilePicker";
import { DynamicProperty } from "@microsoft/sp-component-base";

export interface IspfxHubHeaderProps {
  isDarkTheme: boolean;
  hasTeamsContext: boolean;
  userDisplayName: string;

  title: string;
  targetWebpartTitle: DynamicProperty<string>;
  description: string;
  calloutTitle: string;
  c2aButtonText: string;
  c2aButtonUrl: string;
  searchBoxPlaceholder: string;
  searchBoxButtonText: string;
  onUpdate: (query: string) => void;
  
  imageFile: IFilePickerResult;
}

export interface IspfxHubHeaderState {
  query: string;
}
