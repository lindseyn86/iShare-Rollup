import * as React from "react";
import * as ReactDom from "react-dom";
import { Version } from "@microsoft/sp-core-library";
import {
    IPropertyPaneConfiguration,
    PropertyPaneTextField,
    DynamicDataSharedDepth,
    PropertyPaneDynamicFieldSet,
    PropertyPaneDynamicField,
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart, IWebPartPropertiesMetadata } from "@microsoft/sp-webpart-base";
import { BaseComponentContext, IReadonlyTheme } from "@microsoft/sp-component-base";
import { IDynamicDataPropertyDefinition, IDynamicDataCallables } from "@microsoft/sp-dynamic-data";

import { PropertyFieldFilePicker, IFilePickerResult } from "@pnp/spfx-property-controls/lib/PropertyFieldFilePicker";
import PnPTelemetry from "@pnp/telemetry-js";

import spfxHubHeader from "./components/spfxHubHeader";
import { IspfxHubHeaderProps } from "./components/IspfxHubHeaderProps";
import "../../tailwind.css";

export default class spfxHubHeaderWebPart extends BaseClientSideWebPart<IspfxHubHeaderProps> implements IDynamicDataCallables {
    private _currentQuery: string;
    private _isDarkTheme: boolean = false;

    protected onInit(): Promise<void> {
        // register this web part as dynamic data source
        this.context.dynamicDataSourceManager.initializeSource(this);
        const telemetry = PnPTelemetry.getInstance();
        telemetry.optOut();

        return super.onInit();
    }

    private _updateQuery = (query: string): void => {
        this._currentQuery = query;
        this.context.dynamicDataSourceManager.notifyPropertyChanged("query");
    };

    protected get propertiesMetadata(): IWebPartPropertiesMetadata {
        return {
            targetWebpartTitle: {
                dynamicPropertyType: "string",
            },
        };
    }

    public getPropertyDefinitions(): ReadonlyArray<IDynamicDataPropertyDefinition> {
        return [{ id: "query", title: "Search Query" }];
    }

    public getPropertyValue(propertyId: string): string {
        switch (propertyId) {
            case "query":
                return this._currentQuery;
        }

        throw new Error("Bad property id");
    }

    public render(): void {
        const element: React.ReactElement<IspfxHubHeaderProps> = React.createElement(spfxHubHeader, {
            title: this.properties.title,
            targetWebpartTitle: this.properties.targetWebpartTitle,
            description: this.properties.description,
            imageFile: this.properties.imageFile,
            calloutTitle: this.properties.calloutTitle,
            c2aButtonText: this.properties.c2aButtonText,
            c2aButtonUrl: this.properties.c2aButtonUrl,
            searchBoxPlaceholder: this.properties.searchBoxPlaceholder,
            searchBoxButtonText: this.properties.searchBoxButtonText,
            onUpdate: this._updateQuery,

            isDarkTheme: this._isDarkTheme,
            hasTeamsContext: !!this.context.sdks.microsoftTeams,
            userDisplayName: this.context.pageContext.user.displayName,
        });

        ReactDom.render(element, this.domElement);
    }

    protected onDispose(): void {
        ReactDom.unmountComponentAtNode(this.domElement);
    }

    protected get dataVersion(): Version {
        return Version.parse("1.0");
    }

    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
        return {
            pages: [
                {
                    header: {
                        description: "SPFx Hub Header Properties",
                    },
                    groups: [
                        {
                            groupName: "Base Properties",
                            groupFields: [
                                PropertyPaneTextField("calloutTitle", {
                                    label: "Above Title Text",
                                }),
                                PropertyPaneTextField("title", {
                                    label: "Title",
                                }),
                                PropertyPaneTextField("description", {
                                    label: "Description",
                                    multiline: true,
                                    rows: 6,
                                }),
                                PropertyPaneTextField("c2aButtonText", {
                                    label: "Call to Action Text",
                                }),
                                PropertyPaneTextField("c2aButtonUrl", {
                                    label: "Call to Action URL",
                                }),
                                PropertyPaneTextField("searchBoxPlaceholder", {
                                    label: "Search Box Placeholder Text",
                                }),
                                PropertyPaneTextField("searchBoxButtonText", {
                                    label: "Search Button Text",
                                }),
                                PropertyPaneDynamicFieldSet({
                                    label: "Target Webpart",
                                    fields: [
                                        PropertyPaneDynamicField("targetWebpartTitle", {
                                            label: "Target Webpart Title",
                                        }),
                                    ],
                                    sharedConfiguration: {
                                        depth: DynamicDataSharedDepth.Property,
                                    },
                                }),
                                PropertyFieldFilePicker("imageFile", {
                                    context: this.context as unknown as BaseComponentContext,
                                    filePickerResult: this.properties.imageFile,
                                    onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                                    properties: this.properties,
                                    onSave: (e: IFilePickerResult) => {
                                        console.log(e);
                                        this.properties.imageFile = e;
                                    },
                                    onChanged: (e: IFilePickerResult) => {
                                        console.log(e);
                                        this.properties.imageFile = e;
                                    },
                                    key: "filePickerId",
                                    buttonLabel: "Background Image",
                                    label: "Background Image",
                                    accepts: [".gif", ".jpg", ".jpeg", ".bmp", ".dib", ".tif", ".tiff", ".ico", ".png", ".jxr", ".svg"],
                                }),
                            ],
                        },
                    ],
                },
            ],
        };
    }

    protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
        if (!currentTheme) {
            return;
        }

        this._isDarkTheme = !!currentTheme.isInverted;
        const { semanticColors, palette } = currentTheme;
        const style = this.domElement.style;

        style.setProperty("--tw-fui-themeDarker", palette.themeDarker);
        style.setProperty("--tw-fui-themeDark", palette.themeDark);
        style.setProperty("--tw-fui-themeDarkAlt", palette.themeDarkAlt);
        style.setProperty("--tw-fui-themePrimary", palette.themePrimary);
        style.setProperty("--tw-fui-themeSecondary", palette.themeSecondary);
        style.setProperty("--tw-fui-themeTertiary", palette.themeTertiary);
        style.setProperty("--tw-fui-themeLight", palette.themeLight);
        style.setProperty("--tw-fui-themeLighter", palette.themeLighter);
        style.setProperty("--tw-fui-themeLighterAlt", palette.themeLighterAlt);
        style.setProperty("--tw-fui-black", palette.black);
        style.setProperty("--tw-fui-blackTranslucent40", palette.blackTranslucent40);
        style.setProperty("--tw-fui-neutralDark", palette.neutralDark);
        style.setProperty("--tw-fui-neutralPrimary", palette.neutralPrimary);
        style.setProperty("--tw-fui-neutralPrimaryAlt", palette.neutralPrimaryAlt);
        style.setProperty("--tw-fui-neutralSecondary", palette.neutralSecondary);
        style.setProperty("--tw-fui-neutralSecondaryAlt", palette.neutralSecondaryAlt);
        style.setProperty("--tw-fui-neutralTertiary", palette.neutralTertiary);
        style.setProperty("--tw-fui-neutralTertiaryAlt", palette.neutralTertiaryAlt);
        style.setProperty("--tw-fui-neutralQuaternary", palette.neutralQuaternary);
        style.setProperty("--tw-fui-neutralQuaternaryAlt", palette.neutralQuaternaryAlt);
        style.setProperty("--tw-fui-neutralLight", palette.neutralLight);
        style.setProperty("--tw-fui-neutralLighter", palette.neutralLighter);
        style.setProperty("--tw-fui-neutralLighterAlt", palette.neutralLighterAlt);
        style.setProperty("--tw-fui-accent", palette.accent);
        style.setProperty("--tw-fui-white", palette.white);
        style.setProperty("--tw-fui-whiteTranslucent40", palette.whiteTranslucent40);
        style.setProperty("--tw-fui-yellow", palette.yellow);
        style.setProperty("--tw-fui-yellowLight", palette.yellowLight);
        style.setProperty("--tw-fui-orange", palette.orange);
        style.setProperty("--tw-fui-orangeLight", palette.orangeLight);
        style.setProperty("--tw-fui-orangeLighter", palette.orangeLighter);
        style.setProperty("--tw-fui-redDark", palette.redDark);
        style.setProperty("--tw-fui-red", palette.red);
        style.setProperty("--tw-fui-magentaDark", palette.magentaDark);
        style.setProperty("--tw-fui-magenta", palette.magenta);
        style.setProperty("--tw-fui-magentaLight", palette.magentaLight);
        style.setProperty("--tw-fui-purpleDark", palette.purpleDark);
        style.setProperty("--tw-fui-purple", palette.purple);
        style.setProperty("--tw-fui-purpleLight", palette.purpleLight);
        style.setProperty("--tw-fui-blueDark", palette.blueDark);
        style.setProperty("--tw-fui-blueMid", palette.blueMid);
        style.setProperty("--tw-fui-blue", palette.blue);
        style.setProperty("--tw-fui-blueLight", palette.blueLight);
        style.setProperty("--tw-fui-tealDark", palette.tealDark);
        style.setProperty("--tw-fui-teal", palette.teal);
        style.setProperty("--tw-fui-tealLight", palette.tealLight);
        style.setProperty("--tw-fui-greenDark", palette.greenDark);
        style.setProperty("--tw-fui-green", palette.green);
        style.setProperty("--tw-fui-greenLight", palette.greenLight);

        style.setProperty("--tw-fui-bodyBackground", semanticColors.bodyBackground);
        style.setProperty("--tw-fui-bodyStandoutBackground", semanticColors.bodyStandoutBackground);
        style.setProperty("--tw-fui-bodyFrameBackground", semanticColors.bodyFrameBackground);
        style.setProperty("--tw-fui-bodyFrameDivider", semanticColors.bodyFrameDivider);
        style.setProperty("--tw-fui-bodyText", semanticColors.bodyText);
        style.setProperty("--tw-fui-bodyTextChecked", semanticColors.bodyTextChecked);
        style.setProperty("--tw-fui-bodySubtext", semanticColors.bodySubtext);
        style.setProperty("--tw-fui-bodyDivider", semanticColors.bodyDivider);
        style.setProperty("--tw-fui-disabledBackground", semanticColors.disabledBackground);
        style.setProperty("--tw-fui-disabledText", semanticColors.disabledText);
        style.setProperty("--tw-fui-disabledSubtext", semanticColors.disabledSubtext);
        style.setProperty("--tw-fui-disabledBodyText", semanticColors.disabledBodyText);
        style.setProperty("--tw-fui-disabledBodySubtext", semanticColors.disabledBodySubtext);
        style.setProperty("--tw-fui-focusBorder", semanticColors.focusBorder);
        style.setProperty("--tw-fui-variantBorder", semanticColors.variantBorder);
        style.setProperty("--tw-fui-variantBorderHovered", semanticColors.variantBorderHovered);
        style.setProperty("--tw-fui-defaultStateBackground", semanticColors.defaultStateBackground);
        style.setProperty("--tw-fui-errorText", semanticColors.errorText);
        style.setProperty("--tw-fui-warningText", semanticColors.warningText);
        style.setProperty("--tw-fui-errorBackground", semanticColors.errorBackground);
        style.setProperty("--tw-fui-blockingBackground", semanticColors.blockingBackground);
        style.setProperty("--tw-fui-warningBackground", semanticColors.warningBackground);
        style.setProperty("--tw-fui-warningHighlight", semanticColors.warningHighlight);
        style.setProperty("--tw-fui-successBackground", semanticColors.successBackground);
        style.setProperty("--tw-fui-inputBorder", semanticColors.inputBorder);
        style.setProperty("--tw-fui-inputBorderHovered", semanticColors.inputBorderHovered);
        style.setProperty("--tw-fui-inputBackground", semanticColors.inputBackground);
        style.setProperty("--tw-fui-inputBackgroundChecked", semanticColors.inputBackgroundChecked);
        style.setProperty("--tw-fui-inputBackgroundCheckedHovered", semanticColors.inputBackgroundCheckedHovered);
        style.setProperty("--tw-fui-inputForegroundChecked", semanticColors.inputForegroundChecked);
        style.setProperty("--tw-fui-inputFocusBorderAlt", semanticColors.inputFocusBorderAlt);
        style.setProperty("--tw-fui-smallInputBorder", semanticColors.smallInputBorder);
        style.setProperty("--tw-fui-inputText", semanticColors.inputText);
        style.setProperty("--tw-fui-inputTextHovered", semanticColors.inputTextHovered);
        style.setProperty("--tw-fui-inputPlaceholderText", semanticColors.inputPlaceholderText);
        style.setProperty("--tw-fui-buttonBackground", semanticColors.buttonBackground);
        style.setProperty("--tw-fui-buttonBackgroundChecked", semanticColors.buttonBackgroundChecked);
        style.setProperty("--tw-fui-buttonBackgroundHovered", semanticColors.buttonBackgroundHovered);
        style.setProperty("--tw-fui-buttonBackgroundCheckedHovered", semanticColors.buttonBackgroundCheckedHovered);
        style.setProperty("--tw-fui-buttonBackgroundPressed", semanticColors.buttonBackgroundPressed);
        style.setProperty("--tw-fui-buttonBackgroundDisabled", semanticColors.buttonBackgroundDisabled);
        style.setProperty("--tw-fui-buttonBorder", semanticColors.buttonBorder);
        style.setProperty("--tw-fui-buttonText", semanticColors.buttonText);
        style.setProperty("--tw-fui-buttonTextHovered", semanticColors.buttonTextHovered);
        style.setProperty("--tw-fui-buttonTextChecked", semanticColors.buttonTextChecked);
        style.setProperty("--tw-fui-buttonTextCheckedHovered", semanticColors.buttonTextCheckedHovered);
        style.setProperty("--tw-fui-buttonTextPressed", semanticColors.buttonTextPressed);
        style.setProperty("--tw-fui-buttonTextDisabled", semanticColors.buttonTextDisabled);
        style.setProperty("--tw-fui-buttonBorderDisabled", semanticColors.buttonBorderDisabled);
        style.setProperty("--tw-fui-primaryButtonBackground", semanticColors.primaryButtonBackground);
        style.setProperty("--tw-fui-primaryButtonBackgroundHovered", semanticColors.primaryButtonBackgroundHovered);
        style.setProperty("--tw-fui-primaryButtonBackgroundPressed", semanticColors.primaryButtonBackgroundPressed);
        style.setProperty("--tw-fui-primaryButtonBackgroundDisabled", semanticColors.primaryButtonBackgroundDisabled);
        style.setProperty("--tw-fui-primaryButtonBorder", semanticColors.primaryButtonBorder);
        style.setProperty("--tw-fui-primaryButtonText", semanticColors.primaryButtonText);
        style.setProperty("--tw-fui-primaryButtonTextHovered", semanticColors.primaryButtonTextHovered);
        style.setProperty("--tw-fui-primaryButtonTextPressed", semanticColors.primaryButtonTextPressed);
        style.setProperty("--tw-fui-primaryButtonTextDisabled", semanticColors.primaryButtonTextDisabled);
        style.setProperty("--tw-fui-accentButtonBackground", semanticColors.accentButtonBackground);
        style.setProperty("--tw-fui-accentButtonText", semanticColors.accentButtonText);
        style.setProperty("--tw-fui-menuBackground", semanticColors.menuBackground);
        style.setProperty("--tw-fui-menuDivider", semanticColors.menuDivider);
        style.setProperty("--tw-fui-menuIcon", semanticColors.menuIcon);
        style.setProperty("--tw-fui-menuHeader", semanticColors.menuHeader);
        style.setProperty("--tw-fui-menuItemBackgroundHovered", semanticColors.menuItemBackgroundHovered);
        style.setProperty("--tw-fui-menuItemBackgroundPressed", semanticColors.menuItemBackgroundPressed);
        style.setProperty("--tw-fui-menuItemText", semanticColors.menuItemText);
        style.setProperty("--tw-fui-menuItemTextHovered", semanticColors.menuItemTextHovered);
        style.setProperty("--tw-fui-listBackground", semanticColors.listBackground);
        style.setProperty("--tw-fui-listText", semanticColors.listText);
        style.setProperty("--tw-fui-listItemBackgroundHovered", semanticColors.listItemBackgroundHovered);
        style.setProperty("--tw-fui-listItemBackgroundChecked", semanticColors.listItemBackgroundChecked);
        style.setProperty("--tw-fui-listItemBackgroundCheckedHovered", semanticColors.listItemBackgroundCheckedHovered);
        style.setProperty("--tw-fui-listHeaderBackgroundHovered", semanticColors.listHeaderBackgroundHovered);
        style.setProperty("--tw-fui-listHeaderBackgroundPressed", semanticColors.listHeaderBackgroundPressed);
        style.setProperty("--tw-fui-actionLink", semanticColors.actionLink);
        style.setProperty("--tw-fui-actionLinkHovered", semanticColors.actionLinkHovered);
        style.setProperty("--tw-fui-link", semanticColors.link);
        style.setProperty("--tw-fui-linkHovered", semanticColors.linkHovered);
        style.setProperty("--tw-fui-listTextColor", semanticColors.listTextColor);
        style.setProperty("--tw-fui-menuItemBackgroundChecked", semanticColors.menuItemBackgroundChecked);
    }
}
