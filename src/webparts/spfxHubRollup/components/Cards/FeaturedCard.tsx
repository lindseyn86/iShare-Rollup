import { Persona, PersonaSize, Text } from "@fluentui/react";
import * as React from "react";
import { IBasicCardProps } from "./BasicCard";
import { SanitizedHtml } from "../SanitizedHtml/SanitizedHtml";

export interface IFeaturedCardProps extends IBasicCardProps {
    typeAsWhite: boolean;
}

export const FeaturedCard: React.FunctionComponent<IFeaturedCardProps> = React.forwardRef<HTMLDivElement, IFeaturedCardProps>((props, ref) => {
    return (
        <div
            className="md:flex w-full text-black no-underline mb-4"
            title={`${props.type} "${props.title}" card ${props.resultNum} of ${props.numResults}`}
            ref={ref}
        >
            <div
                role="image"
                title={props.imgAltText || `${props.title} thumbnail`}
                className={`md:w-1/2 aspect-video bg-cover bg-center shadow-lg relative z-20 grow-0 shrink-0 rounded`}
                style={{ backgroundImage: `url("${props.imgUrl}")` }}
            />
            <div className={`flex flex-col grow`}>
                <div className="px-4 py-2">
                    {props.type ? <div className={`uppercase text-lg ${props.typeAsWhite ? `text-white` : ``} max-md:!text-black`}>{props.type}</div> : null}
                </div>
                <div className="bg-white rounded-tr-2xl px-4 py-5 grow flex flex-col">
                    {props.allcaps ? <div className="font-semibold text-xl mb-2 uppercase">{props.title}</div> : <div className="font-semibold text-xl mb-2">{props.title}</div>}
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
