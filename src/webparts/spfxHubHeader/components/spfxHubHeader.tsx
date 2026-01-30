import * as React from "react";
import { IspfxHubHeaderProps, IspfxHubHeaderState } from "./IspfxHubHeaderProps";
import { SearchBox, ActionButton } from "@fluentui/react";
import { normalizeStrForAnchor } from "../../../services/spservice";

export default class spfxHubHeader extends React.Component<IspfxHubHeaderProps, IspfxHubHeaderState> {
    public state: IspfxHubHeaderState = {
        query: "",
    };

    private _goToTargetWebpart(): void {
        if (this.props.targetWebpartTitle) {
            this.props.onUpdate(this.state.query);
            const anchorName = normalizeStrForAnchor(this.props.targetWebpartTitle.tryGetValue() ?? ``);
            document.getElementById(anchorName).scrollIntoView();
        }
    }

    public render(): React.ReactElement<IspfxHubHeaderProps> {
        const { title, description, calloutTitle, c2aButtonText, c2aButtonUrl, searchBoxPlaceholder, searchBoxButtonText, imageFile } = this.props;

        return (
            <section className="bg-cover bg-center" style={{ backgroundImage: `url('${(imageFile || {}).fileAbsoluteUrl}')` }}>
                <div className="container box-border md:flex py-12 px-6 mx-auto gap-5">
                    <div className="headerLeft bg-themePrimary bg-opacity-40 md:w-1/2 lg:w-1/4 text-white p-6">
                        {calloutTitle ? (
                            <div className="border border-white border-solid rounded-sm inline-block py-1 px-2 opacity-80">{calloutTitle}</div>
                        ) : null}
                        {title ? <h1 className="text-2xl my-3 font-semibold">{title}</h1> : null}
                        {description ? <p className="my-6 text-md leading-6 opacity-80">{description}</p> : null}
                        {c2aButtonText ? (
                            <div className="text-right mt-12">
                                <a
                                    href={c2aButtonUrl}
                                    target="_blank"
                                    className="inline-block p-3 bg-white text-themePrimary rounded-sm no-underline hover:bg-gray-200"
                                    rel="noreferrer"
                                    data-interception="off"
                                >
                                    {c2aButtonText}
                                </a>
                            </div>
                        ) : null}
                    </div>
                    <div className="headerRight my-12 md:w-1/2 lg:w-3/4 flex flex-col justify-center">
                        <SearchBox
                            className="text-lg h-12 rounded-sm"
                            placeholder={searchBoxPlaceholder}
                            onChange={(ev: React.ChangeEvent<HTMLInputElement>, newValue: string) => {
                                this.setState(
                                    {
                                        query: newValue,
                                    },
                                    () => {
                                        this.props.onUpdate(newValue);
                                    }
                                );
                            }}
                            value={this.state.query}
                            onSearch={() => this._goToTargetWebpart()}
                        />
                        <div className="text-right mt-3">
                            <ActionButton iconProps={{ iconName: "search" }} className="bg-white rounded-sm px-3" onClick={() => this._goToTargetWebpart()}>
                                {searchBoxButtonText || "Search"}
                            </ActionButton>
                        </div>
                    </div>
                </div>
            </section>
        );
    }
}
