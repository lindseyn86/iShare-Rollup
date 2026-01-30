import * as React from "react";
import { IDropdownOption, Text, FontIcon, Panel, ActionButton } from "@fluentui/react";
import { IRefiner } from "@pnp/sp/presets/all";

import { CheckboxFilter } from "./CheckboxFilter";
import { DropdownFilter } from "./DropdownFilter";

export type IFilterObj = Record<string, string[]>;

export type TFilterType = "checkbox" | "dropdown";

export interface IFilterColumn {
    displayName: string;
    internalName: string;
    type: TFilterType;
    allowMulti: boolean;
}

export interface IFilterProps {
    filterableFields: IFilterColumn[];
    refiners: IRefiner[];
    allRefiners: IRefiner[];
    updateFilters: (filterObj: IFilterObj) => void;
    maxToShow: number;
    filtersSelected: IFilterObj;
    mobile?: boolean;
    horizontal?: boolean;
}

export interface IFilterState {
    filterOptions: IFilterObj;
    availableFilterOptions: IFilterObj;
    filtersSelected: IFilterObj;
    sliderOpen: boolean;
}

export class Filters extends React.Component<IFilterProps, IFilterState> {
    public state: IFilterState = {
        filterOptions: {},
        availableFilterOptions: {},
        filtersSelected: {},
        sliderOpen: false,
    };
    private ManagedPropsMap: Record<string, string> = {};
    private lastChangedCol: string = null;
    private lastWasRemove: boolean = false;

    public componentDidMount(): void {
        this.props.filterableFields.map((filter) => {
            this.ManagedPropsMap[filter.internalName] = filter.internalName;
        });
    }

    public componentDidUpdate(prevProps: IFilterProps): void {
        if (prevProps.refiners !== this.props.refiners) {
            this.setState({
                filterOptions: this.setFilterableFields(this.props.refiners, this.lastWasRemove, this.lastChangedCol),
            });
        }

        if (prevProps.allRefiners !== this.props.allRefiners) {
            const availableFilterOptions = this.setFilterableFields(this.props.allRefiners);
            this.setState({
                availableFilterOptions,
            });
        }

        if (this.state.filtersSelected !== this.props.filtersSelected) {
            this.setState({
                filtersSelected: this.props.filtersSelected,
            });
        }
    }

    private setFilterableFields = (refiners: IRefiner[], removingFilter?: boolean, lastColumnChanged?: string): IFilterObj => {
        if (refiners.length === 0) {
            return {};
        }
        const newFilterState = { ...this.state.availableFilterOptions };
        this.lastChangedCol = lastColumnChanged;

        const refinerObj: Record<string, string[]> = {};
        [...refiners].map((refiner) => {
            if (removingFilter || refiner.Name !== this.ManagedPropsMap[this.lastChangedCol]) {
                const newRefiners = refiner.Entries.map((entry) => {
                    return entry.RefinementName;
                }).sort();

                if (
                    (removingFilter &&
                        refiner.Name === this.ManagedPropsMap[this.lastChangedCol] &&
                        newRefiners.length >= this.state.availableFilterOptions[this.lastChangedCol].length) ||
                    refiner.Name !== this.ManagedPropsMap[this.lastChangedCol]
                ) {
                    refinerObj[refiner.Name] = newRefiners;
                }
            }
        });

        this.props.filterableFields.map((field) => {
            if (refinerObj[this.ManagedPropsMap[field.internalName]]) {
                newFilterState[field.internalName] = refinerObj[this.ManagedPropsMap[field.internalName]];
            }
        });

        return newFilterState;
    };

    private filterTerms(filterName: string, removingFilter: boolean): void {
        this.lastChangedCol = filterName;
        this.lastWasRemove = removingFilter;

        this.props.updateFilters(this.state.filtersSelected);
    }

    private clearFilter = (filtername: string): void => {
        const newSelectedFilters = { ...this.state.filtersSelected };
        newSelectedFilters[filtername] = [];

        this.setState(
            {
                filtersSelected: newSelectedFilters,
            },
            () => {
                this.filterTerms(filtername, true);
            }
        );
    };

    private updateFilters = (ev: React.FormEvent<HTMLDivElement>, item: IDropdownOption, stateKey: string): void => {
        const newSelectedFilters = { ...this.state.filtersSelected };
        newSelectedFilters[stateKey] = newSelectedFilters[stateKey] || [];
        const ogLength = newSelectedFilters[stateKey].length;

        const newSelectedItems = [...newSelectedFilters[stateKey]];

        if (item.selected) {
            // add the option if it's checked
            newSelectedItems.push(item.key as string);
        } else {
            // remove the option if it's unchecked
            const currIndex = newSelectedItems.indexOf(item.key as string);
            if (currIndex > -1) {
                newSelectedItems.splice(currIndex, 1);
            }
        }
        newSelectedFilters[stateKey] = newSelectedItems;

        const isRemoving = newSelectedFilters[stateKey].length < ogLength;
        this.setState(
            {
                filtersSelected: newSelectedFilters,
            },
            () => {
                this.filterTerms(stateKey, isRemoving);
            }
        );
    };

    private _getSelectedFilterCount = (): number => {
        let filterCount = 0;
        for (const key in this.state.filtersSelected) {
            if(Object.prototype.hasOwnProperty.call(this.state.filtersSelected, key)) {
                const filters = this.state.filtersSelected[key];
    
                filterCount += filters.length;
            }
        }

        return filterCount;
    };

    private _getFilterHtml = (): JSX.Element[] => {
        return (this.props.filterableFields || []).map((field, idx) => {
            const baseFilterProps = {
                key: `filter-${idx}`,
                label: `${field.displayName}`,
                selectedKeys: this.state.filtersSelected[field.internalName],
                onChange: (event: React.FormEvent<HTMLDivElement>, item: IDropdownOption) => {
                    this.updateFilters(event, item, field.internalName);
                },
                clearFilter: () => {
                    this.clearFilter(field.internalName);
                },
                options: ((this.state.availableFilterOptions || {})[field.internalName] || []).map((option) => {
                    return {
                        key: option,
                        text: option,
                        disabled:
                            !this.state.filterOptions[field.internalName] ||
                            (this.state.filterOptions[field.internalName] && this.state.filterOptions[field.internalName].indexOf(option) === -1),
                    };
                }),
                multi: field.allowMulti,
            };

            switch (field.type) {
                case "dropdown":
                    return (
                        <div className={`filterWrap flex-1`}>
                            <DropdownFilter {...baseFilterProps} />
                        </div>
                    );
                    break;
                default:
                    return (
                        <div className={`filterWrap flex-1`}>
                            <CheckboxFilter {...baseFilterProps} maxToShow={this.props.maxToShow} />
                        </div>
                    );
                    break;
            }
        });
    };

    public render(): JSX.Element {
        if (this.props.mobile) {
            const filtersSelected = this._getSelectedFilterCount();

            return (
                <div>
                    <ActionButton
                        iconProps={{ iconName: "Filter" }}
                        onClick={() => {
                            this.setState({
                                sliderOpen: true,
                            });
                        }}
                    >
                        Filters{filtersSelected > 0 ? ` (${filtersSelected.toString()})` : null}
                    </ActionButton>
                    <Panel
                        onDismiss={() => {
                            this.setState({
                                sliderOpen: false,
                            });
                        }}
                        isOpen={this.state.sliderOpen}
                    >
                        {this._getFilterHtml()}
                    </Panel>
                </div>
            );
        } else {
            return (
                <>
                    {this.props.mobile ? (
                        <Text variant="xLarge" className={`mainFilterTitle`} block>
                            <FontIcon iconName="Filter" /> Filter by
                        </Text>
                    ) : null}
                    <div className="flex flex-col md:flex-row gap-5">{this._getFilterHtml()}</div>
                </>
            );
        }
    }
}
