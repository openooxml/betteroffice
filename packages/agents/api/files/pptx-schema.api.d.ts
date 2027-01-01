// @betteroffice/agents declaration pptx-schema.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { z } from 'zod';
export declare const pptxSlideIdSchema: z.ZodString;
export declare const pptxRectSchema: z.ZodObject<{
    x: z.ZodNumber;
    y: z.ZodNumber;
    width: z.ZodNumber;
    height: z.ZodNumber;
}, z.core.$strict>;
export declare const pptxRunStyleSchema: z.ZodObject<{
    bold: z.ZodOptional<z.ZodBoolean>;
    italic: z.ZodOptional<z.ZodBoolean>;
    underline: z.ZodOptional<z.ZodEnum<{
        none: "none";
        sng: "sng";
        dbl: "dbl";
    }>>;
    fontSizePt: z.ZodOptional<z.ZodNumber>;
    fontFamily: z.ZodOptional<z.ZodString>;
    color: z.ZodOptional<z.ZodString>;
}, z.core.$strict>;
export declare const pptxEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    text: z.ZodString;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodString;
    story: z.ZodOptional<z.ZodString>;
    op: z.ZodLiteral<"replace_text">;
}, z.core.$strict>, z.ZodObject<{
    paragraphs: z.ZodArray<z.ZodObject<{
        bullet: z.ZodOptional<z.ZodBoolean>;
        alignment: z.ZodOptional<z.ZodEnum<{
            ctr: "ctr";
            r: "r";
            l: "l";
            just: "just";
        }>>;
        runs: z.ZodArray<z.ZodObject<{
            bold: z.ZodOptional<z.ZodBoolean>;
            italic: z.ZodOptional<z.ZodBoolean>;
            underline: z.ZodOptional<z.ZodEnum<{
                none: "none";
                sng: "sng";
                dbl: "dbl";
            }>>;
            fontSizePt: z.ZodOptional<z.ZodNumber>;
            fontFamily: z.ZodOptional<z.ZodString>;
            color: z.ZodOptional<z.ZodString>;
            text: z.ZodString;
        }, z.core.$strict>>;
    }, z.core.$strict>>;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodString;
    story: z.ZodOptional<z.ZodString>;
    op: z.ZodLiteral<"set_paragraphs">;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"find_replace">;
    query: z.ZodString;
    replacement: z.ZodString;
    caseSensitive: z.ZodOptional<z.ZodBoolean>;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_slide">;
    index: z.ZodOptional<z.ZodNumber>;
    layout: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_slide_layout">;
    slide: z.ZodString;
    layout: z.ZodString;
    placeholders: z.ZodOptional<z.ZodArray<z.ZodObject<{
        shape: z.ZodString;
        layoutPlaceholder: z.ZodString;
    }, z.core.$strict>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"duplicate_slide">;
    slide: z.ZodString;
    index: z.ZodOptional<z.ZodNumber>;
    after: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_slide">;
    slide: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"move_slide">;
    slide: z.ZodString;
    index: z.ZodOptional<z.ZodNumber>;
    after: z.ZodOptional<z.ZodString>;
    before: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_text_box">;
    slide: z.ZodString;
    name: z.ZodString;
    rect: z.ZodObject<{
        x: z.ZodNumber;
        y: z.ZodNumber;
        width: z.ZodNumber;
        height: z.ZodNumber;
    }, z.core.$strict>;
    text: z.ZodString;
    style: z.ZodOptional<z.ZodObject<{
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodEnum<{
            none: "none";
            sng: "sng";
            dbl: "dbl";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
        color: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_shape">;
    slide: z.ZodString;
    name: z.ZodString;
    rect: z.ZodObject<{
        x: z.ZodNumber;
        y: z.ZodNumber;
        width: z.ZodNumber;
        height: z.ZodNumber;
    }, z.core.$strict>;
    geometry: z.ZodEnum<{
        line: "line";
        rect: "rect";
        roundRect: "roundRect";
        ellipse: "ellipse";
        triangle: "triangle";
        diamond: "diamond";
        rightArrow: "rightArrow";
        chevron: "chevron";
    }>;
    fill: z.ZodOptional<z.ZodNullable<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_image">;
    slide: z.ZodString;
    name: z.ZodString;
    rect: z.ZodObject<{
        x: z.ZodNumber;
        y: z.ZodNumber;
        width: z.ZodNumber;
        height: z.ZodNumber;
    }, z.core.$strict>;
    contentType: z.ZodEnum<{
        "image/png": "image/png";
        "image/jpeg": "image/jpeg";
        "image/gif": "image/gif";
        "image/webp": "image/webp";
    }>;
    base64: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    row: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodOptional<z.ZodString>;
    ref: z.ZodOptional<z.ZodString>;
    op: z.ZodLiteral<"insert_table_row">;
}, z.core.$strict>, z.ZodObject<{
    row: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodOptional<z.ZodString>;
    ref: z.ZodOptional<z.ZodString>;
    op: z.ZodLiteral<"delete_table_row">;
}, z.core.$strict>, z.ZodObject<{
    column: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
    width: z.ZodOptional<z.ZodEnum<{
        split: "split";
        copy: "copy";
    }>>;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodOptional<z.ZodString>;
    ref: z.ZodOptional<z.ZodString>;
    op: z.ZodLiteral<"insert_table_column">;
}, z.core.$strict>, z.ZodObject<{
    column: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
    slide: z.ZodOptional<z.ZodString>;
    shape: z.ZodOptional<z.ZodString>;
    ref: z.ZodOptional<z.ZodString>;
    op: z.ZodLiteral<"delete_table_column">;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_comment">;
    slide: z.ZodString;
    author: z.ZodString;
    initials: z.ZodOptional<z.ZodString>;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodString>;
    position: z.ZodOptional<z.ZodObject<{
        x: z.ZodNumber;
        y: z.ZodNumber;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"reply_comment">;
    comment: z.ZodString;
    author: z.ZodString;
    initials: z.ZodOptional<z.ZodString>;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"resolve_comment">;
    comment: z.ZodString;
    resolved: z.ZodOptional<z.ZodBoolean>;
    done: z.ZodOptional<z.ZodBoolean>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_notes">;
    slide: z.ZodString;
    text: z.ZodString;
}, z.core.$strict>], "op">;
export declare const pptxBatchSchema: z.ZodObject<{
    version: z.ZodString;
    edits: z.ZodArray<z.ZodDiscriminatedUnion<[z.ZodObject<{
        text: z.ZodString;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodString;
        story: z.ZodOptional<z.ZodString>;
        op: z.ZodLiteral<"replace_text">;
    }, z.core.$strict>, z.ZodObject<{
        paragraphs: z.ZodArray<z.ZodObject<{
            bullet: z.ZodOptional<z.ZodBoolean>;
            alignment: z.ZodOptional<z.ZodEnum<{
                ctr: "ctr";
                r: "r";
                l: "l";
                just: "just";
            }>>;
            runs: z.ZodArray<z.ZodObject<{
                bold: z.ZodOptional<z.ZodBoolean>;
                italic: z.ZodOptional<z.ZodBoolean>;
                underline: z.ZodOptional<z.ZodEnum<{
                    none: "none";
                    sng: "sng";
                    dbl: "dbl";
                }>>;
                fontSizePt: z.ZodOptional<z.ZodNumber>;
                fontFamily: z.ZodOptional<z.ZodString>;
                color: z.ZodOptional<z.ZodString>;
                text: z.ZodString;
            }, z.core.$strict>>;
        }, z.core.$strict>>;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodString;
        story: z.ZodOptional<z.ZodString>;
        op: z.ZodLiteral<"set_paragraphs">;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"find_replace">;
        query: z.ZodString;
        replacement: z.ZodString;
        caseSensitive: z.ZodOptional<z.ZodBoolean>;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_slide">;
        index: z.ZodOptional<z.ZodNumber>;
        layout: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_slide_layout">;
        slide: z.ZodString;
        layout: z.ZodString;
        placeholders: z.ZodOptional<z.ZodArray<z.ZodObject<{
            shape: z.ZodString;
            layoutPlaceholder: z.ZodString;
        }, z.core.$strict>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"duplicate_slide">;
        slide: z.ZodString;
        index: z.ZodOptional<z.ZodNumber>;
        after: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_slide">;
        slide: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"move_slide">;
        slide: z.ZodString;
        index: z.ZodOptional<z.ZodNumber>;
        after: z.ZodOptional<z.ZodString>;
        before: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_text_box">;
        slide: z.ZodString;
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        text: z.ZodString;
        style: z.ZodOptional<z.ZodObject<{
            bold: z.ZodOptional<z.ZodBoolean>;
            italic: z.ZodOptional<z.ZodBoolean>;
            underline: z.ZodOptional<z.ZodEnum<{
                none: "none";
                sng: "sng";
                dbl: "dbl";
            }>>;
            fontSizePt: z.ZodOptional<z.ZodNumber>;
            fontFamily: z.ZodOptional<z.ZodString>;
            color: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_shape">;
        slide: z.ZodString;
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        geometry: z.ZodEnum<{
            line: "line";
            rect: "rect";
            roundRect: "roundRect";
            ellipse: "ellipse";
            triangle: "triangle";
            diamond: "diamond";
            rightArrow: "rightArrow";
            chevron: "chevron";
        }>;
        fill: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_image">;
        slide: z.ZodString;
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        contentType: z.ZodEnum<{
            "image/png": "image/png";
            "image/jpeg": "image/jpeg";
            "image/gif": "image/gif";
            "image/webp": "image/webp";
        }>;
        base64: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        row: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
        position: z.ZodEnum<{
            before: "before";
            after: "after";
        }>;
        cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodOptional<z.ZodString>;
        ref: z.ZodOptional<z.ZodString>;
        op: z.ZodLiteral<"insert_table_row">;
    }, z.core.$strict>, z.ZodObject<{
        row: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodOptional<z.ZodString>;
        ref: z.ZodOptional<z.ZodString>;
        op: z.ZodLiteral<"delete_table_row">;
    }, z.core.$strict>, z.ZodObject<{
        column: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
        position: z.ZodEnum<{
            before: "before";
            after: "after";
        }>;
        cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
        width: z.ZodOptional<z.ZodEnum<{
            split: "split";
            copy: "copy";
        }>>;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodOptional<z.ZodString>;
        ref: z.ZodOptional<z.ZodString>;
        op: z.ZodLiteral<"insert_table_column">;
    }, z.core.$strict>, z.ZodObject<{
        column: z.ZodOptional<z.ZodUnion<readonly [z.ZodNumber, z.ZodString]>>;
        slide: z.ZodOptional<z.ZodString>;
        shape: z.ZodOptional<z.ZodString>;
        ref: z.ZodOptional<z.ZodString>;
        op: z.ZodLiteral<"delete_table_column">;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_comment">;
        slide: z.ZodString;
        author: z.ZodString;
        initials: z.ZodOptional<z.ZodString>;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodString>;
        position: z.ZodOptional<z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
        }, z.core.$strict>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"reply_comment">;
        comment: z.ZodString;
        author: z.ZodString;
        initials: z.ZodOptional<z.ZodString>;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"resolve_comment">;
        comment: z.ZodString;
        resolved: z.ZodOptional<z.ZodBoolean>;
        done: z.ZodOptional<z.ZodBoolean>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_notes">;
        slide: z.ZodString;
        text: z.ZodString;
    }, z.core.$strict>], "op">>;
}, z.core.$strict>;
export type PptxAgentEdit = z.infer<typeof pptxEditSchema>;
export type PptxAgentBatch = z.infer<typeof pptxBatchSchema>;
export declare const pptxProposalSlideEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    type: z.ZodLiteral<"insertSlide">;
    ref: z.ZodOptional<z.ZodString>;
    afterSlideId: z.ZodNullable<z.ZodString>;
    layoutPartPath: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"duplicateSlide">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    afterSlideId: z.ZodOptional<z.ZodNullable<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"deleteSlide">;
    slideId: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"moveSlide">;
    slideId: z.ZodString;
    afterSlideId: z.ZodNullable<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideLayout">;
    slideId: z.ZodString;
    layoutPartPath: z.ZodString;
    mapping: z.ZodOptional<z.ZodArray<z.ZodTuple<[z.ZodString, z.ZodNumber], null>>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideBackground">;
    slideId: z.ZodString;
    background: z.ZodNullable<z.ZodObject<{
        type: z.ZodEnum<{
            solid: "solid";
            none: "none";
            gradient: "gradient";
        }>;
        color: z.ZodOptional<z.ZodObject<{
            rgb: z.ZodOptional<z.ZodString>;
            themeColor: z.ZodOptional<z.ZodString>;
            themeTint: z.ZodOptional<z.ZodString>;
            themeShade: z.ZodOptional<z.ZodString>;
            auto: z.ZodOptional<z.ZodBoolean>;
            luminanceModulation: z.ZodOptional<z.ZodNumber>;
            luminanceOffset: z.ZodOptional<z.ZodNumber>;
            saturationModulation: z.ZodOptional<z.ZodNumber>;
            alpha: z.ZodOptional<z.ZodNumber>;
            transforms: z.ZodOptional<z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
                kind: z.ZodEnum<{
                    tint: "tint";
                    shade: "shade";
                    hue: "hue";
                    hueMod: "hueMod";
                    hueOff: "hueOff";
                    sat: "sat";
                    satMod: "satMod";
                    satOff: "satOff";
                    lum: "lum";
                    lumMod: "lumMod";
                    lumOff: "lumOff";
                    red: "red";
                    redMod: "redMod";
                    redOff: "redOff";
                    green: "green";
                    greenMod: "greenMod";
                    greenOff: "greenOff";
                    blue: "blue";
                    blueMod: "blueMod";
                    blueOff: "blueOff";
                    alpha: "alpha";
                    alphaMod: "alphaMod";
                    alphaOff: "alphaOff";
                }>;
                value: z.ZodNumber;
            }, z.core.$strict>, z.ZodObject<{
                kind: z.ZodEnum<{
                    comp: "comp";
                    inv: "inv";
                    gray: "gray";
                    gamma: "gamma";
                    invGamma: "invGamma";
                }>;
            }, z.core.$strict>]>>>;
        }, z.core.$strict>>;
        gradient: z.ZodOptional<z.ZodObject<{
            type: z.ZodString;
            angle: z.ZodOptional<z.ZodNumber>;
            stops: z.ZodArray<z.ZodObject<{
                position: z.ZodNumber;
                color: z.ZodObject<{
                    rgb: z.ZodOptional<z.ZodString>;
                    themeColor: z.ZodOptional<z.ZodString>;
                    themeTint: z.ZodOptional<z.ZodString>;
                    themeShade: z.ZodOptional<z.ZodString>;
                    auto: z.ZodOptional<z.ZodBoolean>;
                    luminanceModulation: z.ZodOptional<z.ZodNumber>;
                    luminanceOffset: z.ZodOptional<z.ZodNumber>;
                    saturationModulation: z.ZodOptional<z.ZodNumber>;
                    alpha: z.ZodOptional<z.ZodNumber>;
                    transforms: z.ZodOptional<z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
                        kind: z.ZodEnum<{
                            tint: "tint";
                            shade: "shade";
                            hue: "hue";
                            hueMod: "hueMod";
                            hueOff: "hueOff";
                            sat: "sat";
                            satMod: "satMod";
                            satOff: "satOff";
                            lum: "lum";
                            lumMod: "lumMod";
                            lumOff: "lumOff";
                            red: "red";
                            redMod: "redMod";
                            redOff: "redOff";
                            green: "green";
                            greenMod: "greenMod";
                            greenOff: "greenOff";
                            blue: "blue";
                            blueMod: "blueMod";
                            blueOff: "blueOff";
                            alpha: "alpha";
                            alphaMod: "alphaMod";
                            alphaOff: "alphaOff";
                        }>;
                        value: z.ZodNumber;
                    }, z.core.$strict>, z.ZodObject<{
                        kind: z.ZodEnum<{
                            comp: "comp";
                            inv: "inv";
                            gray: "gray";
                            gamma: "gamma";
                            invGamma: "invGamma";
                        }>;
                    }, z.core.$strict>]>>>;
                }, z.core.$strict>;
            }, z.core.$strict>>;
        }, z.core.$strict>>;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideHidden">;
    slideId: z.ZodString;
    hidden: z.ZodBoolean;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideTransition">;
    slideId: z.ZodString;
    transition: z.ZodNullable<z.ZodObject<{
        effect: z.ZodDiscriminatedUnion<[z.ZodObject<{
            type: z.ZodLiteral<"none">;
        }, z.core.$strict>, z.ZodObject<{
            type: z.ZodEnum<{
                cut: "cut";
                fade: "fade";
            }>;
            throughBlack: z.ZodOptional<z.ZodBoolean>;
        }, z.core.$strict>, z.ZodObject<{
            type: z.ZodEnum<{
                push: "push";
                wipe: "wipe";
            }>;
            direction: z.ZodOptional<z.ZodEnum<{
                left: "left";
                right: "right";
                up: "up";
                down: "down";
            }>>;
        }, z.core.$strict>, z.ZodObject<{
            type: z.ZodLiteral<"split">;
            orientation: z.ZodOptional<z.ZodEnum<{
                horizontal: "horizontal";
                vertical: "vertical";
            }>>;
            motion: z.ZodOptional<z.ZodEnum<{
                in: "in";
                out: "out";
            }>>;
        }, z.core.$strict>], "type">;
        speed: z.ZodOptional<z.ZodEnum<{
            medium: "medium";
            slow: "slow";
            fast: "fast";
        }>>;
        durationMs: z.ZodOptional<z.ZodNumber>;
        advanceOnClick: z.ZodOptional<z.ZodBoolean>;
        advanceAfterMs: z.ZodOptional<z.ZodNumber>;
    }, z.core.$strict>>;
}, z.core.$strict>], "type">;
export type PptxProposalSlideEdit = z.infer<typeof pptxProposalSlideEditSchema>;
export declare const pptxProposalShapeEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    type: z.ZodLiteral<"addTextBox">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        text: z.ZodString;
        style: z.ZodObject<{
            bold: z.ZodOptional<z.ZodBoolean>;
            italic: z.ZodOptional<z.ZodBoolean>;
            underline: z.ZodOptional<z.ZodEnum<{
                none: "none";
                sng: "sng";
                dbl: "dbl";
            }>>;
            fontSizePt: z.ZodOptional<z.ZodNumber>;
            fontFamily: z.ZodOptional<z.ZodString>;
            color: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addShape">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        geometry: z.ZodString;
        fill: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addPicture">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        contentType: z.ZodEnum<{
            "image/png": "image/png";
            "image/jpeg": "image/jpeg";
            "image/gif": "image/gif";
            "image/bmp": "image/bmp";
            "image/tiff": "image/tiff";
            "image/svg+xml": "image/svg+xml";
            "image/webp": "image/webp";
            "image/jpg": "image/jpg";
        }>;
        mediaBase64: z.ZodString;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addTable">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodOptional<z.ZodString>;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        rows: z.ZodNumber;
        columns: z.ZodNumber;
        cells: z.ZodOptional<z.ZodArray<z.ZodArray<z.ZodString>>>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"removeShape">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"groupShapes">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    shapeIds: z.ZodArray<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"ungroupShapes">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"reorderShape">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    to: z.ZodEnum<{
        front: "front";
        back: "back";
        backward: "backward";
        forward: "forward";
    }>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"insertTableRow">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"deleteTableRow">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"insertTableColumn">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
    width: z.ZodOptional<z.ZodEnum<{
        split: "split";
        copy: "copy";
    }>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"deleteTableColumn">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
}, z.core.$strict>], "type">;
export declare const pptxProposalEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    type: z.ZodLiteral<"insertSlide">;
    ref: z.ZodOptional<z.ZodString>;
    afterSlideId: z.ZodNullable<z.ZodString>;
    layoutPartPath: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"duplicateSlide">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    afterSlideId: z.ZodOptional<z.ZodNullable<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"deleteSlide">;
    slideId: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"moveSlide">;
    slideId: z.ZodString;
    afterSlideId: z.ZodNullable<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideLayout">;
    slideId: z.ZodString;
    layoutPartPath: z.ZodString;
    mapping: z.ZodOptional<z.ZodArray<z.ZodTuple<[z.ZodString, z.ZodNumber], null>>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideBackground">;
    slideId: z.ZodString;
    background: z.ZodNullable<z.ZodObject<{
        type: z.ZodEnum<{
            solid: "solid";
            none: "none";
            gradient: "gradient";
        }>;
        color: z.ZodOptional<z.ZodObject<{
            rgb: z.ZodOptional<z.ZodString>;
            themeColor: z.ZodOptional<z.ZodString>;
            themeTint: z.ZodOptional<z.ZodString>;
            themeShade: z.ZodOptional<z.ZodString>;
            auto: z.ZodOptional<z.ZodBoolean>;
            luminanceModulation: z.ZodOptional<z.ZodNumber>;
            luminanceOffset: z.ZodOptional<z.ZodNumber>;
            saturationModulation: z.ZodOptional<z.ZodNumber>;
            alpha: z.ZodOptional<z.ZodNumber>;
            transforms: z.ZodOptional<z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
                kind: z.ZodEnum<{
                    tint: "tint";
                    shade: "shade";
                    hue: "hue";
                    hueMod: "hueMod";
                    hueOff: "hueOff";
                    sat: "sat";
                    satMod: "satMod";
                    satOff: "satOff";
                    lum: "lum";
                    lumMod: "lumMod";
                    lumOff: "lumOff";
                    red: "red";
                    redMod: "redMod";
                    redOff: "redOff";
                    green: "green";
                    greenMod: "greenMod";
                    greenOff: "greenOff";
                    blue: "blue";
                    blueMod: "blueMod";
                    blueOff: "blueOff";
                    alpha: "alpha";
                    alphaMod: "alphaMod";
                    alphaOff: "alphaOff";
                }>;
                value: z.ZodNumber;
            }, z.core.$strict>, z.ZodObject<{
                kind: z.ZodEnum<{
                    comp: "comp";
                    inv: "inv";
                    gray: "gray";
                    gamma: "gamma";
                    invGamma: "invGamma";
                }>;
            }, z.core.$strict>]>>>;
        }, z.core.$strict>>;
        gradient: z.ZodOptional<z.ZodObject<{
            type: z.ZodString;
            angle: z.ZodOptional<z.ZodNumber>;
            stops: z.ZodArray<z.ZodObject<{
                position: z.ZodNumber;
                color: z.ZodObject<{
                    rgb: z.ZodOptional<z.ZodString>;
                    themeColor: z.ZodOptional<z.ZodString>;
                    themeTint: z.ZodOptional<z.ZodString>;
                    themeShade: z.ZodOptional<z.ZodString>;
                    auto: z.ZodOptional<z.ZodBoolean>;
                    luminanceModulation: z.ZodOptional<z.ZodNumber>;
                    luminanceOffset: z.ZodOptional<z.ZodNumber>;
                    saturationModulation: z.ZodOptional<z.ZodNumber>;
                    alpha: z.ZodOptional<z.ZodNumber>;
                    transforms: z.ZodOptional<z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
                        kind: z.ZodEnum<{
                            tint: "tint";
                            shade: "shade";
                            hue: "hue";
                            hueMod: "hueMod";
                            hueOff: "hueOff";
                            sat: "sat";
                            satMod: "satMod";
                            satOff: "satOff";
                            lum: "lum";
                            lumMod: "lumMod";
                            lumOff: "lumOff";
                            red: "red";
                            redMod: "redMod";
                            redOff: "redOff";
                            green: "green";
                            greenMod: "greenMod";
                            greenOff: "greenOff";
                            blue: "blue";
                            blueMod: "blueMod";
                            blueOff: "blueOff";
                            alpha: "alpha";
                            alphaMod: "alphaMod";
                            alphaOff: "alphaOff";
                        }>;
                        value: z.ZodNumber;
                    }, z.core.$strict>, z.ZodObject<{
                        kind: z.ZodEnum<{
                            comp: "comp";
                            inv: "inv";
                            gray: "gray";
                            gamma: "gamma";
                            invGamma: "invGamma";
                        }>;
                    }, z.core.$strict>]>>>;
                }, z.core.$strict>;
            }, z.core.$strict>>;
        }, z.core.$strict>>;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideHidden">;
    slideId: z.ZodString;
    hidden: z.ZodBoolean;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setSlideTransition">;
    slideId: z.ZodString;
    transition: z.ZodNullable<z.ZodObject<{
        effect: z.ZodDiscriminatedUnion<[z.ZodObject<{
            type: z.ZodLiteral<"none">;
        }, z.core.$strict>, z.ZodObject<{
            type: z.ZodEnum<{
                cut: "cut";
                fade: "fade";
            }>;
            throughBlack: z.ZodOptional<z.ZodBoolean>;
        }, z.core.$strict>, z.ZodObject<{
            type: z.ZodEnum<{
                push: "push";
                wipe: "wipe";
            }>;
            direction: z.ZodOptional<z.ZodEnum<{
                left: "left";
                right: "right";
                up: "up";
                down: "down";
            }>>;
        }, z.core.$strict>, z.ZodObject<{
            type: z.ZodLiteral<"split">;
            orientation: z.ZodOptional<z.ZodEnum<{
                horizontal: "horizontal";
                vertical: "vertical";
            }>>;
            motion: z.ZodOptional<z.ZodEnum<{
                in: "in";
                out: "out";
            }>>;
        }, z.core.$strict>], "type">;
        speed: z.ZodOptional<z.ZodEnum<{
            medium: "medium";
            slow: "slow";
            fast: "fast";
        }>>;
        durationMs: z.ZodOptional<z.ZodNumber>;
        advanceOnClick: z.ZodOptional<z.ZodBoolean>;
        advanceAfterMs: z.ZodOptional<z.ZodNumber>;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addTextBox">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        text: z.ZodString;
        style: z.ZodObject<{
            bold: z.ZodOptional<z.ZodBoolean>;
            italic: z.ZodOptional<z.ZodBoolean>;
            underline: z.ZodOptional<z.ZodEnum<{
                none: "none";
                sng: "sng";
                dbl: "dbl";
            }>>;
            fontSizePt: z.ZodOptional<z.ZodNumber>;
            fontFamily: z.ZodOptional<z.ZodString>;
            color: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addShape">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        geometry: z.ZodString;
        fill: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addPicture">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodString;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        contentType: z.ZodEnum<{
            "image/png": "image/png";
            "image/jpeg": "image/jpeg";
            "image/gif": "image/gif";
            "image/bmp": "image/bmp";
            "image/tiff": "image/tiff";
            "image/svg+xml": "image/svg+xml";
            "image/webp": "image/webp";
            "image/jpg": "image/jpg";
        }>;
        mediaBase64: z.ZodString;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"addTable">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    draft: z.ZodObject<{
        name: z.ZodOptional<z.ZodString>;
        rect: z.ZodObject<{
            x: z.ZodNumber;
            y: z.ZodNumber;
            width: z.ZodNumber;
            height: z.ZodNumber;
        }, z.core.$strict>;
        rows: z.ZodNumber;
        columns: z.ZodNumber;
        cells: z.ZodOptional<z.ZodArray<z.ZodArray<z.ZodString>>>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"removeShape">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"groupShapes">;
    ref: z.ZodOptional<z.ZodString>;
    slideId: z.ZodString;
    shapeIds: z.ZodArray<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"ungroupShapes">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"reorderShape">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    to: z.ZodEnum<{
        front: "front";
        back: "back";
        backward: "backward";
        forward: "forward";
    }>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"insertTableRow">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"deleteTableRow">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"insertTableColumn">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodOptional<z.ZodArray<z.ZodString>>;
    width: z.ZodOptional<z.ZodEnum<{
        split: "split";
        copy: "copy";
    }>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"deleteTableColumn">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    index: z.ZodNumber;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"replaceText">;
    storyId: z.ZodString;
    start: z.ZodNumber;
    end: z.ZodNumber;
    text: z.ZodString;
    style: z.ZodOptional<z.ZodNullable<z.ZodObject<{
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodEnum<{
            none: "none";
            sng: "sng";
            dbl: "dbl";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
        color: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"formatText">;
    storyId: z.ZodString;
    start: z.ZodNumber;
    end: z.ZodNumber;
    patch: z.ZodObject<{
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodEnum<{
            none: "none";
            sng: "sng";
            dbl: "dbl";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
        color: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setParagraphAlignment">;
    storyId: z.ZodString;
    start: z.ZodNumber;
    end: z.ZodNumber;
    alignment: z.ZodNullable<z.ZodEnum<{
        dist: "dist";
        ctr: "ctr";
        r: "r";
        l: "l";
        just: "just";
        justLow: "justLow";
        thaiDist: "thaiDist";
    }>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setParagraphBullet">;
    storyId: z.ZodString;
    start: z.ZodNumber;
    end: z.ZodNumber;
    bullet: z.ZodNullable<z.ZodDiscriminatedUnion<[z.ZodObject<{
        type: z.ZodLiteral<"none">;
    }, z.core.$strict>, z.ZodObject<{
        type: z.ZodLiteral<"character">;
        value: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        type: z.ZodLiteral<"autoNumber">;
        scheme: z.ZodEnum<{
            arabicParenBoth: "arabicParenBoth";
            arabicParenR: "arabicParenR";
            arabicPeriod: "arabicPeriod";
            alphaLcParenBoth: "alphaLcParenBoth";
            alphaLcParenR: "alphaLcParenR";
            alphaLcPeriod: "alphaLcPeriod";
            alphaUcParenBoth: "alphaUcParenBoth";
            alphaUcParenR: "alphaUcParenR";
            alphaUcPeriod: "alphaUcPeriod";
            romanLcParenBoth: "romanLcParenBoth";
            romanLcParenR: "romanLcParenR";
            romanLcPeriod: "romanLcPeriod";
            romanUcParenBoth: "romanUcParenBoth";
            romanUcParenR: "romanUcParenR";
            romanUcPeriod: "romanUcPeriod";
            arabicPlain: "arabicPlain";
        }>;
        startAt: z.ZodOptional<z.ZodNumber>;
    }, z.core.$strict>], "type">>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setStoryParagraphs">;
    storyId: z.ZodString;
    paragraphs: z.ZodArray<z.ZodObject<{
        alignment: z.ZodOptional<z.ZodNullable<z.ZodEnum<{
            dist: "dist";
            ctr: "ctr";
            r: "r";
            l: "l";
            just: "just";
            justLow: "justLow";
            thaiDist: "thaiDist";
        }>>>;
        bullet: z.ZodOptional<z.ZodBoolean>;
        runs: z.ZodArray<z.ZodObject<{
            text: z.ZodString;
            style: z.ZodOptional<z.ZodObject<{
                bold: z.ZodOptional<z.ZodBoolean>;
                italic: z.ZodOptional<z.ZodBoolean>;
                underline: z.ZodOptional<z.ZodEnum<{
                    none: "none";
                    sng: "sng";
                    dbl: "dbl";
                }>>;
                fontSizePt: z.ZodOptional<z.ZodNumber>;
                fontFamily: z.ZodOptional<z.ZodString>;
                color: z.ZodOptional<z.ZodString>;
            }, z.core.$strict>>;
        }, z.core.$strict>>;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setShapeRect">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    rect: z.ZodObject<{
        x: z.ZodNumber;
        y: z.ZodNumber;
        width: z.ZodNumber;
        height: z.ZodNumber;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setShapeFill">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    color: z.ZodNullable<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setShapeStroke">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    stroke: z.ZodObject<{
        color: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        widthPt: z.ZodOptional<z.ZodNullable<z.ZodNumber>>;
    }, z.core.$strict>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setShapeAdjust">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    adjustments: z.ZodRecord<z.ZodString, z.ZodNumber>;
}, z.core.$strict>, z.ZodObject<{
    type: z.ZodLiteral<"setShapeRotation">;
    slideId: z.ZodString;
    shapeId: z.ZodString;
    degrees: z.ZodNumber;
}, z.core.$strict>], "type">;
export type PptxProposalShapeEdit = z.infer<typeof pptxProposalShapeEditSchema>;
export type PptxProposalEdit = z.infer<typeof pptxProposalEditSchema>;
