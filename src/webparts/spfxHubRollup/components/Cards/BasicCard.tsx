import { Persona, PersonaSize, Text } from "@fluentui/react";
import * as React from "react";
import { IPerson } from "../IspfxHubRollupProps";
import { SanitizedHtml } from "../SanitizedHtml/SanitizedHtml";

export interface IBasicCardProps {
    title: string;
    allcaps: boolean;
    type: string;
    description: string;
    categories: string[];
    imgUrl: string;
    imgAltText: string;
    urlButtons: { url: string; text: string }[];
    user: IPerson;
    resultNum: number;
    numResults: number;
    key?: string;
    ref?: React.Ref<HTMLDivElement>;
}

export const BasicCard: React.FunctionComponent<IBasicCardProps> = React.forwardRef<HTMLDivElement, IBasicCardProps>((props, ref) => {
    return (
        <div className="sm:w-1/2 lg:w-1/3 p-3 box-border">
            <div
                className="flex flex-col h-full w-full rounded overflow-hidden shadow-lg hover:shadow-gray-400 focus:shadow-gray-400 text-black bg-white no-underline transition-shadow group duration-300"
                title={`${props.type || ``} "${props.title}" card ${props.resultNum} of ${props.numResults}`}
                tabIndex={0}
                ref={ref}
            >
                {props.imgUrl && (
                    <div
                        role="image"
                        title={props.imgAltText || `${props.title} thumbnail`}
                        className="w-full aspect-4/1 bg-cover bg-center bg-no-repeat"
                        data-imgUrl={props.imgUrl}
                        style={{ backgroundImage: `url("${props.imgUrl}")` }}
                    />
                )}
                <div className="flex flex-col grow">
                    <div className="px-4 py-3 grow">
{props.type ? (
  <div className="py-3 flex flex-wrap items-center text-xs uppercase text-gray-500">
    {(Array.isArray(props.type) ? props.type : props.type.split(',')).map((t, i, arr) => (
      <React.Fragment key={i}>
        <span>{t.trim()}</span>
        {i < arr.length - 1 && <span className="mx-2 text-gray-400">|</span>}
      </React.Fragment>
    ))}
  </div>
) : null}                        {props.allcaps ? <div className="font-semibold text-lg mb-2 uppercase">{props.title}</div> : <div className="font-semibold text-lg mb-2">{props.title}</div>}
                        {props.description ? <SanitizedHtml html={props.description} className="text-gray-700 text-base" /> : null}
                        {props.user && props.user.display ? (
                            <div style={{ padding: "10px 0" }}>
                                <Text block style={{ fontWeight: 500 }}>
                                    {props.user.fieldLabel}
                                </Text>
                                <a
                                    href={`mailto:${props.user.email}`}
                                    style={{
                                        border: 0,
                                        background: `none`,
                                        padding: "5px 0",
                                        margin: 0,
                                        display: `block`,
                                        textDecoration: "none",
                                        color: "inherit",
                                    }}
                                    title={`Send email to ${props.user.email}`}
                                >
                                    <Persona
                                        size={PersonaSize.size32}
                                        imageAlt={`${props.user.display}'s picture`}
                                        text={`${props.user.display}`}
                                        imageUrl={`/_layouts/15/userphoto.aspx?size=L&accountname=${props.user.email}`}
                                    />
                                </a>
                            </div>
                        ) : null}
                    </div>
                    <div className="mt-auto px-4 py-3 flex flex-col gap-2">
                        <div className={`flex gap-2 flex-wrap`}>
                            {props.categories && props.categories.length > 0
                                ? (props.categories || [])
                                    .filter((category) => category && category !== "")
                                    .map((category, idx) => (
                                        <div
                                            className="inline-block bg-gray-200 rounded-sm px-3 py-1 text-xs font-semibold text-gray-700"
                                            key={`category-${category}-${idx}`}
                                        >
                                            #{category}
                                        </div>
                                    ))
                                : null}
                        </div>
                        {props.urlButtons && props.urlButtons.length > 0 ? (
                            <div className="flex gap-2">
                                {props.urlButtons.map((urlButton, idx) => (
                                    <a
                                        key={`urlButton-${idx}`}
                                        href={urlButton.url}
                                        className="flex-1 px-4 py-3 text-center bg-themePrimary text-white font-semibold rounded hover:bg-themePrimaryDark transition-colors duration-300"
                                        title={urlButton.text}
                                        target="_blank"
                                        rel="noopener noreferrer"
                                        data-interception="off"
                                    >
                                        {urlButton.text}
                                    </a>
                                ))}
                            </div>
                        ) : null}
                    </div>
                </div>
            </div>
        </div>
    );
});
