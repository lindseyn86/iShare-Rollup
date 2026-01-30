import * as React from "react";
import DOMPurify from "isomorphic-dompurify";

export interface ISanitizedHtmlProps {
    /** HTML to render */
    html: string;
    /** Additional classnames to apply */
    className?: string;
}

export const DOMPurifyConfig: DOMPurify.Config = {
    FORBID_ATTR: ["style", "width", "height"],
    FORBID_TAGS: ["script", "iframe", "object", "embed"],
};

/** Component to consistently render DOMPurified (sanitized) HTML in a `<p />` tag. */
export const SanitizedHtml: React.FunctionComponent<ISanitizedHtmlProps> = (props: React.PropsWithChildren<ISanitizedHtmlProps>) => {
    return (
        <p
            className={props.className || ``}
            dangerouslySetInnerHTML={{
                __html: DOMPurify.sanitize(props.html, DOMPurifyConfig),
            }}
            ref={(pRef) => {
                if (pRef) {
                    pRef.querySelectorAll("a").forEach((anchEl) => {
                        anchEl.target = "_blank";
                        anchEl.setAttribute("data-interception", "off");
                    });
                }
            }}
        />
    );
};
