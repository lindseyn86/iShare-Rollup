import * as React from "react";

import { IDropdownOption, Text, Dropdown } from "@fluentui/react";

export interface IDropdownFilterProps {
    onChange: (event: React.FormEvent<HTMLDivElement>, item: IDropdownOption) => void;
    clearFilter: () => void;
    options: IDropdownOption[];
    label: string;
    selectedKeys: string[];
    multi: boolean;
}

export const DropdownFilter: React.FunctionComponent<IDropdownFilterProps> = (props) => {
    const allDisabled =
        props.options.filter((option) => {
            return option.disabled;
        }).length === props.options.length;

    const handleUpdate = (ev: React.FormEvent<HTMLDivElement>, option: IDropdownOption): void => {
        props.onChange(ev, option);
    };

    return (
        <div className={`filterWrap`}>
            <Text variant="medium" block nowrap className={`filterTitle font-semibold mb-1 text-bodyText`}>
                {props.label}
            </Text>
            <div className="flex gap-3">
                <div className="grow">
                    {(props.options || []).length > 0 && (props.selectedKeys || []).length > 0 && allDisabled ? (
                        <Text variant="xSmall" block className={`filterSub`}>
                            No results, try clearing this filter
                        </Text>
                    ) : (
                        <Dropdown title={props.label} multiSelect={props.multi} options={props.options} selectedKeys={props.selectedKeys} onChange={handleUpdate} />
                    )}
                </div>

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
            </div>

            {props.options.length === 0 ? <div className={`notFound`}>No options available</div> : null}
        </div>
    );
};
