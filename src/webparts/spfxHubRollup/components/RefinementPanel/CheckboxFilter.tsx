import * as React from "react";

import { IDropdownOption, Checkbox, Text } from "@fluentui/react";

export interface ICheckboxFilterProps {
    onChange: (event: React.FormEvent<HTMLDivElement>, item: IDropdownOption) => void;
    clearFilter: () => void;
    options: IDropdownOption[];
    label: string;
    selectedKeys: string[];
    maxToShow: number;
    multi: boolean;
}

export const CheckboxFilter: React.FunctionComponent<ICheckboxFilterProps> = (props) => {
    const [showAll, setShowAll] = React.useState<boolean>(false);

    const allDisabled =
        props.options.filter((option) => {
            return option.disabled;
        }).length === props.options.length;

    function handleUpdate(option: IDropdownOption): void {
        props.onChange(null, option);
    }

    function CheckIfOptionSelected(option: IDropdownOption): boolean {
        return (
            (props.selectedKeys || []).filter((selectedOption: string) => {
                return selectedOption === option.key;
            }).length > 0
        );
    }

    function GetFilterHtml(option: IDropdownOption, key: string): JSX.Element {
        return (
            <div className={`filterItem py-1`} key={key}>
                <Checkbox
                    label={option.text}
                    onRenderLabel={() => {
                        return <span className={`text-bodyText`}>{option.text}</span>;
                    }}
                    onChange={(ev, checked: boolean) => {
                        option.selected = checked;
                        handleUpdate(option);
                    }}
                    checked={CheckIfOptionSelected(option)}
                    disabled={option.disabled}
                    styles={{ label: { width: "100%" } }}
                />
            </div>
        );
    }
    return (
        <div className={`filterWrap`} role={`group`}>
            <Text variant="medium" block nowrap className={`filterTitle font-semibold mb-1 text-bodyText`}>
                {props.label}
            </Text>
            {(props.options || []).length > 0 && (props.selectedKeys || []).length > 0 && allDisabled ? (
                <div>
                    <Text variant="xSmall" block className={`filterSub`}>
                        No results, try clearing this filter
                    </Text>
                </div>
            ) : null}
            {props.options.map((option: IDropdownOption, idx: number) => {
                if (!showAll && idx + 1 > props.maxToShow) {
                    return null;
                }

                return GetFilterHtml(option, `filter-option-${props.label}-${idx}`);
            })}
            {props.options.length > props.maxToShow ? (
                <div>
                    <a
                        href="#"
                        onClick={(ev) => {
                            ev.preventDefault();
                            setShowAll(!showAll);
                        }}
                    >
                        Show {showAll ? "Less" : "More"}
                    </a>
                </div>
            ) : null}

            {(props.selectedKeys || []).length > 0 ? (
                <div>
                    <Text variant="xSmall" block className={`filterSub`}>
                        {props.selectedKeys.length} selected
                    </Text>
                    <Text variant="xSmall" block className={`filterSub`}>
                        <a
                            href="#"
                            onClick={(ev) => {
                                ev.preventDefault();
                                props.clearFilter();
                            }}
                        >
                            Clear Filter
                        </a>
                    </Text>
                </div>
            ) : null}

            {props.options.length === 0 ? <div className={`notFound`}>No options available</div> : null}
        </div>
    );
};
