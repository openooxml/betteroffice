// @betteroffice/agents declaration docx-schema.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { z } from 'zod';
import type { YrsKeptReason } from '@betteroffice/docx/yrs';
declare const docxPlainEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    op: z.ZodLiteral<"set_runs">;
    paragraph: z.ZodString;
    revision: z.ZodNumber;
    runs: z.ZodArray<z.ZodObject<{
        run: z.ZodString;
        text: z.ZodString;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_section_break">;
    before: z.ZodOptional<z.ZodString>;
    after: z.ZodOptional<z.ZodString>;
    kind: z.ZodEnum<{
        continuous: "continuous";
        nextPage: "nextPage";
        oddPage: "oddPage";
        evenPage: "evenPage";
    }>;
}, z.core.$strict>, z.ZodObject<{
    orientation: z.ZodOptional<z.ZodEnum<{
        portrait: "portrait";
        landscape: "landscape";
    }>>;
    pageWidth: z.ZodOptional<z.ZodNumber>;
    pageHeight: z.ZodOptional<z.ZodNumber>;
    margins: z.ZodOptional<z.ZodObject<{
        top: z.ZodOptional<z.ZodNumber>;
        bottom: z.ZodOptional<z.ZodNumber>;
        left: z.ZodOptional<z.ZodNumber>;
        right: z.ZodOptional<z.ZodNumber>;
        header: z.ZodOptional<z.ZodNumber>;
        footer: z.ZodOptional<z.ZodNumber>;
        gutter: z.ZodOptional<z.ZodNumber>;
    }, z.core.$strict>>;
    op: z.ZodLiteral<"set_section">;
    section: z.ZodNumber;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_paragraph_style">;
    paragraph: z.ZodString;
    style: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_language">;
    paragraph: z.ZodOptional<z.ZodString>;
    match: z.ZodOptional<z.ZodString>;
    style: z.ZodOptional<z.ZodString>;
    defaults: z.ZodOptional<z.ZodLiteral<true>>;
    lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"format_text">;
    match: z.ZodString;
    bold: z.ZodOptional<z.ZodBoolean>;
    italic: z.ZodOptional<z.ZodBoolean>;
    underline: z.ZodOptional<z.ZodBoolean>;
    strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
        sngStrike: "sngStrike";
        dblStrike: "dblStrike";
        noStrike: "noStrike";
    }>]>>;
    verticalAlign: z.ZodOptional<z.ZodEnum<{
        superscript: "superscript";
        subscript: "subscript";
    }>>;
    color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
        themeColor: z.ZodEnum<{
            accent1: "accent1";
            accent2: "accent2";
            accent3: "accent3";
            accent4: "accent4";
            accent5: "accent5";
            accent6: "accent6";
            background1: "background1";
            text1: "text1";
            background2: "background2";
            text2: "text2";
            hyperlink: "hyperlink";
            dark1: "dark1";
            light1: "light1";
            dark2: "dark2";
            light2: "light2";
            followedHyperlink: "followedHyperlink";
        }>;
    }, z.core.$strict>]>>;
    highlight: z.ZodOptional<z.ZodEnum<{
        red: "red";
        green: "green";
        blue: "blue";
        black: "black";
        cyan: "cyan";
        darkBlue: "darkBlue";
        darkCyan: "darkCyan";
        darkGray: "darkGray";
        darkGreen: "darkGreen";
        darkMagenta: "darkMagenta";
        darkRed: "darkRed";
        darkYellow: "darkYellow";
        lightGray: "lightGray";
        magenta: "magenta";
        white: "white";
        yellow: "yellow";
    }>>;
    fontSizePt: z.ZodOptional<z.ZodNumber>;
    fontFamily: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_comment">;
    match: z.ZodString;
    author: z.ZodString;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"reply_comment">;
    comment: z.ZodString;
    author: z.ZodString;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"resolve_comment">;
    comment: z.ZodString;
    done: z.ZodOptional<z.ZodBoolean>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"replace_comment_text">;
    comment: z.ZodString;
    find: z.ZodString;
    replace: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_comment">;
    comment: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_paragraph">;
    paragraph: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_table">;
    after: z.ZodString;
    rows: z.ZodArray<z.ZodArray<z.ZodString>>;
    style: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_table_row">;
    row: z.ZodString;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodArray<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_table_row">;
    row: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"merge_cells">;
    from: z.ZodString;
    to: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_paragraphs">;
    after: z.ZodOptional<z.ZodString>;
    before: z.ZodOptional<z.ZodString>;
    paragraphs: z.ZodArray<z.ZodObject<{
        text: z.ZodString;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>>;
    runFormat: z.ZodOptional<z.ZodEnum<{
        anchor: "anchor";
        style: "style";
    }>>;
    list: z.ZodOptional<z.ZodEnum<{
        continue: "continue";
    }>>;
}, z.core.$strict>], "op">;
declare const docxInputEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    op: z.ZodLiteral<"set_runs">;
    paragraph: z.ZodString;
    revision: z.ZodNumber;
    runs: z.ZodArray<z.ZodObject<{
        run: z.ZodString;
        text: z.ZodString;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_section_break">;
    before: z.ZodOptional<z.ZodString>;
    after: z.ZodOptional<z.ZodString>;
    kind: z.ZodEnum<{
        continuous: "continuous";
        nextPage: "nextPage";
        oddPage: "oddPage";
        evenPage: "evenPage";
    }>;
}, z.core.$strict>, z.ZodObject<{
    orientation: z.ZodOptional<z.ZodEnum<{
        portrait: "portrait";
        landscape: "landscape";
    }>>;
    pageWidth: z.ZodOptional<z.ZodNumber>;
    pageHeight: z.ZodOptional<z.ZodNumber>;
    margins: z.ZodOptional<z.ZodObject<{
        top: z.ZodOptional<z.ZodNumber>;
        bottom: z.ZodOptional<z.ZodNumber>;
        left: z.ZodOptional<z.ZodNumber>;
        right: z.ZodOptional<z.ZodNumber>;
        header: z.ZodOptional<z.ZodNumber>;
        footer: z.ZodOptional<z.ZodNumber>;
        gutter: z.ZodOptional<z.ZodNumber>;
    }, z.core.$strict>>;
    op: z.ZodLiteral<"set_section">;
    section: z.ZodNumber;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_paragraph_style">;
    paragraph: z.ZodString;
    style: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_language">;
    paragraph: z.ZodOptional<z.ZodString>;
    match: z.ZodOptional<z.ZodString>;
    style: z.ZodOptional<z.ZodString>;
    defaults: z.ZodOptional<z.ZodLiteral<true>>;
    lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"format_text">;
    match: z.ZodString;
    bold: z.ZodOptional<z.ZodBoolean>;
    italic: z.ZodOptional<z.ZodBoolean>;
    underline: z.ZodOptional<z.ZodBoolean>;
    strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
        sngStrike: "sngStrike";
        dblStrike: "dblStrike";
        noStrike: "noStrike";
    }>]>>;
    verticalAlign: z.ZodOptional<z.ZodEnum<{
        superscript: "superscript";
        subscript: "subscript";
    }>>;
    color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
        themeColor: z.ZodEnum<{
            accent1: "accent1";
            accent2: "accent2";
            accent3: "accent3";
            accent4: "accent4";
            accent5: "accent5";
            accent6: "accent6";
            background1: "background1";
            text1: "text1";
            background2: "background2";
            text2: "text2";
            hyperlink: "hyperlink";
            dark1: "dark1";
            light1: "light1";
            dark2: "dark2";
            light2: "light2";
            followedHyperlink: "followedHyperlink";
        }>;
    }, z.core.$strict>]>>;
    highlight: z.ZodOptional<z.ZodEnum<{
        red: "red";
        green: "green";
        blue: "blue";
        black: "black";
        cyan: "cyan";
        darkBlue: "darkBlue";
        darkCyan: "darkCyan";
        darkGray: "darkGray";
        darkGreen: "darkGreen";
        darkMagenta: "darkMagenta";
        darkRed: "darkRed";
        darkYellow: "darkYellow";
        lightGray: "lightGray";
        magenta: "magenta";
        white: "white";
        yellow: "yellow";
    }>>;
    fontSizePt: z.ZodOptional<z.ZodNumber>;
    fontFamily: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_comment">;
    match: z.ZodString;
    author: z.ZodString;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"reply_comment">;
    comment: z.ZodString;
    author: z.ZodString;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"resolve_comment">;
    comment: z.ZodString;
    done: z.ZodOptional<z.ZodBoolean>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"replace_comment_text">;
    comment: z.ZodString;
    find: z.ZodString;
    replace: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_comment">;
    comment: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_paragraph">;
    paragraph: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_table">;
    after: z.ZodString;
    rows: z.ZodArray<z.ZodArray<z.ZodString>>;
    style: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_table_row">;
    row: z.ZodString;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodArray<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_table_row">;
    row: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"merge_cells">;
    from: z.ZodString;
    to: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_paragraphs">;
    after: z.ZodOptional<z.ZodString>;
    before: z.ZodOptional<z.ZodString>;
    paragraphs: z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
        runs: z.ZodOptional<z.ZodNever>;
        text: z.ZodString;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        text: z.ZodOptional<z.ZodNever>;
        runs: z.ZodArray<z.ZodObject<{
            text: z.ZodString;
            bold: z.ZodOptional<z.ZodBoolean>;
            italic: z.ZodOptional<z.ZodBoolean>;
            underline: z.ZodOptional<z.ZodBoolean>;
        }, z.core.$strict>>;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>]>>;
    runFormat: z.ZodOptional<z.ZodEnum<{
        anchor: "anchor";
        style: "style";
    }>>;
    list: z.ZodOptional<z.ZodEnum<{
        continue: "continue";
    }>>;
}, z.core.$strict>], "op">;
export declare const docxEditSchema: z.ZodDiscriminatedUnion<[z.ZodObject<{
    op: z.ZodLiteral<"set_runs">;
    paragraph: z.ZodString;
    revision: z.ZodNumber;
    runs: z.ZodArray<z.ZodObject<{
        run: z.ZodString;
        text: z.ZodString;
    }, z.core.$strict>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_section_break">;
    before: z.ZodOptional<z.ZodString>;
    after: z.ZodOptional<z.ZodString>;
    kind: z.ZodEnum<{
        continuous: "continuous";
        nextPage: "nextPage";
        oddPage: "oddPage";
        evenPage: "evenPage";
    }>;
}, z.core.$strict>, z.ZodObject<{
    orientation: z.ZodOptional<z.ZodEnum<{
        portrait: "portrait";
        landscape: "landscape";
    }>>;
    pageWidth: z.ZodOptional<z.ZodNumber>;
    pageHeight: z.ZodOptional<z.ZodNumber>;
    margins: z.ZodOptional<z.ZodObject<{
        top: z.ZodOptional<z.ZodNumber>;
        bottom: z.ZodOptional<z.ZodNumber>;
        left: z.ZodOptional<z.ZodNumber>;
        right: z.ZodOptional<z.ZodNumber>;
        header: z.ZodOptional<z.ZodNumber>;
        footer: z.ZodOptional<z.ZodNumber>;
        gutter: z.ZodOptional<z.ZodNumber>;
    }, z.core.$strict>>;
    op: z.ZodLiteral<"set_section">;
    section: z.ZodNumber;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_paragraph_style">;
    paragraph: z.ZodString;
    style: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"set_language">;
    paragraph: z.ZodOptional<z.ZodString>;
    match: z.ZodOptional<z.ZodString>;
    style: z.ZodOptional<z.ZodString>;
    defaults: z.ZodOptional<z.ZodLiteral<true>>;
    lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"format_text">;
    match: z.ZodString;
    bold: z.ZodOptional<z.ZodBoolean>;
    italic: z.ZodOptional<z.ZodBoolean>;
    underline: z.ZodOptional<z.ZodBoolean>;
    strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
        sngStrike: "sngStrike";
        dblStrike: "dblStrike";
        noStrike: "noStrike";
    }>]>>;
    verticalAlign: z.ZodOptional<z.ZodEnum<{
        superscript: "superscript";
        subscript: "subscript";
    }>>;
    color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
        themeColor: z.ZodEnum<{
            accent1: "accent1";
            accent2: "accent2";
            accent3: "accent3";
            accent4: "accent4";
            accent5: "accent5";
            accent6: "accent6";
            background1: "background1";
            text1: "text1";
            background2: "background2";
            text2: "text2";
            hyperlink: "hyperlink";
            dark1: "dark1";
            light1: "light1";
            dark2: "dark2";
            light2: "light2";
            followedHyperlink: "followedHyperlink";
        }>;
    }, z.core.$strict>]>>;
    highlight: z.ZodOptional<z.ZodEnum<{
        red: "red";
        green: "green";
        blue: "blue";
        black: "black";
        cyan: "cyan";
        darkBlue: "darkBlue";
        darkCyan: "darkCyan";
        darkGray: "darkGray";
        darkGreen: "darkGreen";
        darkMagenta: "darkMagenta";
        darkRed: "darkRed";
        darkYellow: "darkYellow";
        lightGray: "lightGray";
        magenta: "magenta";
        white: "white";
        yellow: "yellow";
    }>>;
    fontSizePt: z.ZodOptional<z.ZodNumber>;
    fontFamily: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"add_comment">;
    match: z.ZodString;
    author: z.ZodString;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"reply_comment">;
    comment: z.ZodString;
    author: z.ZodString;
    text: z.ZodString;
    date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"resolve_comment">;
    comment: z.ZodString;
    done: z.ZodOptional<z.ZodBoolean>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"replace_comment_text">;
    comment: z.ZodString;
    find: z.ZodString;
    replace: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_comment">;
    comment: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_paragraph">;
    paragraph: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_table">;
    after: z.ZodString;
    rows: z.ZodArray<z.ZodArray<z.ZodString>>;
    style: z.ZodOptional<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_table_row">;
    row: z.ZodString;
    position: z.ZodEnum<{
        before: "before";
        after: "after";
    }>;
    cells: z.ZodArray<z.ZodString>;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"delete_table_row">;
    row: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"merge_cells">;
    from: z.ZodString;
    to: z.ZodString;
}, z.core.$strict>, z.ZodObject<{
    op: z.ZodLiteral<"insert_paragraphs">;
    after: z.ZodOptional<z.ZodString>;
    before: z.ZodOptional<z.ZodString>;
    paragraphs: z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
        text: z.ZodString;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        runs: z.ZodArray<z.ZodObject<{
            text: z.ZodString;
            bold: z.ZodOptional<z.ZodBoolean>;
            italic: z.ZodOptional<z.ZodBoolean>;
            underline: z.ZodOptional<z.ZodBoolean>;
        }, z.core.$strict>>;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>]>>;
    runFormat: z.ZodOptional<z.ZodEnum<{
        anchor: "anchor";
        style: "style";
    }>>;
    list: z.ZodOptional<z.ZodEnum<{
        continue: "continue";
    }>>;
}, z.core.$strict>], "op">;
export declare const docxVersionSchema: z.ZodNumber;
declare const docxPlainBatchSchema: z.ZodObject<{
    version: z.ZodNumber;
    edits: z.ZodArray<z.ZodDiscriminatedUnion<[z.ZodObject<{
        op: z.ZodLiteral<"set_runs">;
        paragraph: z.ZodString;
        revision: z.ZodNumber;
        runs: z.ZodArray<z.ZodObject<{
            run: z.ZodString;
            text: z.ZodString;
        }, z.core.$strict>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_section_break">;
        before: z.ZodOptional<z.ZodString>;
        after: z.ZodOptional<z.ZodString>;
        kind: z.ZodEnum<{
            continuous: "continuous";
            nextPage: "nextPage";
            oddPage: "oddPage";
            evenPage: "evenPage";
        }>;
    }, z.core.$strict>, z.ZodObject<{
        orientation: z.ZodOptional<z.ZodEnum<{
            portrait: "portrait";
            landscape: "landscape";
        }>>;
        pageWidth: z.ZodOptional<z.ZodNumber>;
        pageHeight: z.ZodOptional<z.ZodNumber>;
        margins: z.ZodOptional<z.ZodObject<{
            top: z.ZodOptional<z.ZodNumber>;
            bottom: z.ZodOptional<z.ZodNumber>;
            left: z.ZodOptional<z.ZodNumber>;
            right: z.ZodOptional<z.ZodNumber>;
            header: z.ZodOptional<z.ZodNumber>;
            footer: z.ZodOptional<z.ZodNumber>;
            gutter: z.ZodOptional<z.ZodNumber>;
        }, z.core.$strict>>;
        op: z.ZodLiteral<"set_section">;
        section: z.ZodNumber;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_paragraph_style">;
        paragraph: z.ZodString;
        style: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_language">;
        paragraph: z.ZodOptional<z.ZodString>;
        match: z.ZodOptional<z.ZodString>;
        style: z.ZodOptional<z.ZodString>;
        defaults: z.ZodOptional<z.ZodLiteral<true>>;
        lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"format_text">;
        match: z.ZodString;
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodBoolean>;
        strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
            sngStrike: "sngStrike";
            dblStrike: "dblStrike";
            noStrike: "noStrike";
        }>]>>;
        verticalAlign: z.ZodOptional<z.ZodEnum<{
            superscript: "superscript";
            subscript: "subscript";
        }>>;
        color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
            themeColor: z.ZodEnum<{
                accent1: "accent1";
                accent2: "accent2";
                accent3: "accent3";
                accent4: "accent4";
                accent5: "accent5";
                accent6: "accent6";
                background1: "background1";
                text1: "text1";
                background2: "background2";
                text2: "text2";
                hyperlink: "hyperlink";
                dark1: "dark1";
                light1: "light1";
                dark2: "dark2";
                light2: "light2";
                followedHyperlink: "followedHyperlink";
            }>;
        }, z.core.$strict>]>>;
        highlight: z.ZodOptional<z.ZodEnum<{
            red: "red";
            green: "green";
            blue: "blue";
            black: "black";
            cyan: "cyan";
            darkBlue: "darkBlue";
            darkCyan: "darkCyan";
            darkGray: "darkGray";
            darkGreen: "darkGreen";
            darkMagenta: "darkMagenta";
            darkRed: "darkRed";
            darkYellow: "darkYellow";
            lightGray: "lightGray";
            magenta: "magenta";
            white: "white";
            yellow: "yellow";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_comment">;
        match: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"reply_comment">;
        comment: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"resolve_comment">;
        comment: z.ZodString;
        done: z.ZodOptional<z.ZodBoolean>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"replace_comment_text">;
        comment: z.ZodString;
        find: z.ZodString;
        replace: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_comment">;
        comment: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_paragraph">;
        paragraph: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table">;
        after: z.ZodString;
        rows: z.ZodArray<z.ZodArray<z.ZodString>>;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table_row">;
        row: z.ZodString;
        position: z.ZodEnum<{
            before: "before";
            after: "after";
        }>;
        cells: z.ZodArray<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_table_row">;
        row: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"merge_cells">;
        from: z.ZodString;
        to: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_paragraphs">;
        after: z.ZodOptional<z.ZodString>;
        before: z.ZodOptional<z.ZodString>;
        paragraphs: z.ZodArray<z.ZodObject<{
            text: z.ZodString;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>>;
        runFormat: z.ZodOptional<z.ZodEnum<{
            anchor: "anchor";
            style: "style";
        }>>;
        list: z.ZodOptional<z.ZodEnum<{
            continue: "continue";
        }>>;
    }, z.core.$strict>], "op">>;
}, z.core.$strict>;
declare const docxInputBatchSchema: z.ZodObject<{
    version: z.ZodNumber;
    edits: z.ZodArray<z.ZodDiscriminatedUnion<[z.ZodObject<{
        op: z.ZodLiteral<"set_runs">;
        paragraph: z.ZodString;
        revision: z.ZodNumber;
        runs: z.ZodArray<z.ZodObject<{
            run: z.ZodString;
            text: z.ZodString;
        }, z.core.$strict>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_section_break">;
        before: z.ZodOptional<z.ZodString>;
        after: z.ZodOptional<z.ZodString>;
        kind: z.ZodEnum<{
            continuous: "continuous";
            nextPage: "nextPage";
            oddPage: "oddPage";
            evenPage: "evenPage";
        }>;
    }, z.core.$strict>, z.ZodObject<{
        orientation: z.ZodOptional<z.ZodEnum<{
            portrait: "portrait";
            landscape: "landscape";
        }>>;
        pageWidth: z.ZodOptional<z.ZodNumber>;
        pageHeight: z.ZodOptional<z.ZodNumber>;
        margins: z.ZodOptional<z.ZodObject<{
            top: z.ZodOptional<z.ZodNumber>;
            bottom: z.ZodOptional<z.ZodNumber>;
            left: z.ZodOptional<z.ZodNumber>;
            right: z.ZodOptional<z.ZodNumber>;
            header: z.ZodOptional<z.ZodNumber>;
            footer: z.ZodOptional<z.ZodNumber>;
            gutter: z.ZodOptional<z.ZodNumber>;
        }, z.core.$strict>>;
        op: z.ZodLiteral<"set_section">;
        section: z.ZodNumber;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_paragraph_style">;
        paragraph: z.ZodString;
        style: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_language">;
        paragraph: z.ZodOptional<z.ZodString>;
        match: z.ZodOptional<z.ZodString>;
        style: z.ZodOptional<z.ZodString>;
        defaults: z.ZodOptional<z.ZodLiteral<true>>;
        lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"format_text">;
        match: z.ZodString;
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodBoolean>;
        strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
            sngStrike: "sngStrike";
            dblStrike: "dblStrike";
            noStrike: "noStrike";
        }>]>>;
        verticalAlign: z.ZodOptional<z.ZodEnum<{
            superscript: "superscript";
            subscript: "subscript";
        }>>;
        color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
            themeColor: z.ZodEnum<{
                accent1: "accent1";
                accent2: "accent2";
                accent3: "accent3";
                accent4: "accent4";
                accent5: "accent5";
                accent6: "accent6";
                background1: "background1";
                text1: "text1";
                background2: "background2";
                text2: "text2";
                hyperlink: "hyperlink";
                dark1: "dark1";
                light1: "light1";
                dark2: "dark2";
                light2: "light2";
                followedHyperlink: "followedHyperlink";
            }>;
        }, z.core.$strict>]>>;
        highlight: z.ZodOptional<z.ZodEnum<{
            red: "red";
            green: "green";
            blue: "blue";
            black: "black";
            cyan: "cyan";
            darkBlue: "darkBlue";
            darkCyan: "darkCyan";
            darkGray: "darkGray";
            darkGreen: "darkGreen";
            darkMagenta: "darkMagenta";
            darkRed: "darkRed";
            darkYellow: "darkYellow";
            lightGray: "lightGray";
            magenta: "magenta";
            white: "white";
            yellow: "yellow";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_comment">;
        match: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"reply_comment">;
        comment: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"resolve_comment">;
        comment: z.ZodString;
        done: z.ZodOptional<z.ZodBoolean>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"replace_comment_text">;
        comment: z.ZodString;
        find: z.ZodString;
        replace: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_comment">;
        comment: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_paragraph">;
        paragraph: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table">;
        after: z.ZodString;
        rows: z.ZodArray<z.ZodArray<z.ZodString>>;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table_row">;
        row: z.ZodString;
        position: z.ZodEnum<{
            before: "before";
            after: "after";
        }>;
        cells: z.ZodArray<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_table_row">;
        row: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"merge_cells">;
        from: z.ZodString;
        to: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_paragraphs">;
        after: z.ZodOptional<z.ZodString>;
        before: z.ZodOptional<z.ZodString>;
        paragraphs: z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
            runs: z.ZodOptional<z.ZodNever>;
            text: z.ZodString;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>, z.ZodObject<{
            text: z.ZodOptional<z.ZodNever>;
            runs: z.ZodArray<z.ZodObject<{
                text: z.ZodString;
                bold: z.ZodOptional<z.ZodBoolean>;
                italic: z.ZodOptional<z.ZodBoolean>;
                underline: z.ZodOptional<z.ZodBoolean>;
            }, z.core.$strict>>;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>]>>;
        runFormat: z.ZodOptional<z.ZodEnum<{
            anchor: "anchor";
            style: "style";
        }>>;
        list: z.ZodOptional<z.ZodEnum<{
            continue: "continue";
        }>>;
    }, z.core.$strict>], "op">>;
}, z.core.$strict>;
export declare const createDocxBatchSchema: (maxEdits?: number) => z.ZodObject<{
    version: z.ZodNumber;
    edits: z.ZodArray<z.ZodDiscriminatedUnion<[z.ZodObject<{
        op: z.ZodLiteral<"set_runs">;
        paragraph: z.ZodString;
        revision: z.ZodNumber;
        runs: z.ZodArray<z.ZodObject<{
            run: z.ZodString;
            text: z.ZodString;
        }, z.core.$strict>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_section_break">;
        before: z.ZodOptional<z.ZodString>;
        after: z.ZodOptional<z.ZodString>;
        kind: z.ZodEnum<{
            continuous: "continuous";
            nextPage: "nextPage";
            oddPage: "oddPage";
            evenPage: "evenPage";
        }>;
    }, z.core.$strict>, z.ZodObject<{
        orientation: z.ZodOptional<z.ZodEnum<{
            portrait: "portrait";
            landscape: "landscape";
        }>>;
        pageWidth: z.ZodOptional<z.ZodNumber>;
        pageHeight: z.ZodOptional<z.ZodNumber>;
        margins: z.ZodOptional<z.ZodObject<{
            top: z.ZodOptional<z.ZodNumber>;
            bottom: z.ZodOptional<z.ZodNumber>;
            left: z.ZodOptional<z.ZodNumber>;
            right: z.ZodOptional<z.ZodNumber>;
            header: z.ZodOptional<z.ZodNumber>;
            footer: z.ZodOptional<z.ZodNumber>;
            gutter: z.ZodOptional<z.ZodNumber>;
        }, z.core.$strict>>;
        op: z.ZodLiteral<"set_section">;
        section: z.ZodNumber;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_paragraph_style">;
        paragraph: z.ZodString;
        style: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_language">;
        paragraph: z.ZodOptional<z.ZodString>;
        match: z.ZodOptional<z.ZodString>;
        style: z.ZodOptional<z.ZodString>;
        defaults: z.ZodOptional<z.ZodLiteral<true>>;
        lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"format_text">;
        match: z.ZodString;
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodBoolean>;
        strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
            sngStrike: "sngStrike";
            dblStrike: "dblStrike";
            noStrike: "noStrike";
        }>]>>;
        verticalAlign: z.ZodOptional<z.ZodEnum<{
            superscript: "superscript";
            subscript: "subscript";
        }>>;
        color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
            themeColor: z.ZodEnum<{
                accent1: "accent1";
                accent2: "accent2";
                accent3: "accent3";
                accent4: "accent4";
                accent5: "accent5";
                accent6: "accent6";
                background1: "background1";
                text1: "text1";
                background2: "background2";
                text2: "text2";
                hyperlink: "hyperlink";
                dark1: "dark1";
                light1: "light1";
                dark2: "dark2";
                light2: "light2";
                followedHyperlink: "followedHyperlink";
            }>;
        }, z.core.$strict>]>>;
        highlight: z.ZodOptional<z.ZodEnum<{
            red: "red";
            green: "green";
            blue: "blue";
            black: "black";
            cyan: "cyan";
            darkBlue: "darkBlue";
            darkCyan: "darkCyan";
            darkGray: "darkGray";
            darkGreen: "darkGreen";
            darkMagenta: "darkMagenta";
            darkRed: "darkRed";
            darkYellow: "darkYellow";
            lightGray: "lightGray";
            magenta: "magenta";
            white: "white";
            yellow: "yellow";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_comment">;
        match: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"reply_comment">;
        comment: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"resolve_comment">;
        comment: z.ZodString;
        done: z.ZodOptional<z.ZodBoolean>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"replace_comment_text">;
        comment: z.ZodString;
        find: z.ZodString;
        replace: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_comment">;
        comment: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_paragraph">;
        paragraph: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table">;
        after: z.ZodString;
        rows: z.ZodArray<z.ZodArray<z.ZodString>>;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table_row">;
        row: z.ZodString;
        position: z.ZodEnum<{
            before: "before";
            after: "after";
        }>;
        cells: z.ZodArray<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_table_row">;
        row: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"merge_cells">;
        from: z.ZodString;
        to: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_paragraphs">;
        after: z.ZodOptional<z.ZodString>;
        before: z.ZodOptional<z.ZodString>;
        paragraphs: z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
            text: z.ZodString;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>, z.ZodObject<{
            runs: z.ZodArray<z.ZodObject<{
                text: z.ZodString;
                bold: z.ZodOptional<z.ZodBoolean>;
                italic: z.ZodOptional<z.ZodBoolean>;
                underline: z.ZodOptional<z.ZodBoolean>;
            }, z.core.$strict>>;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>]>>;
        runFormat: z.ZodOptional<z.ZodEnum<{
            anchor: "anchor";
            style: "style";
        }>>;
        list: z.ZodOptional<z.ZodEnum<{
            continue: "continue";
        }>>;
    }, z.core.$strict>], "op">>;
}, z.core.$strict>;
export declare const docxBatchSchema: z.ZodObject<{
    version: z.ZodNumber;
    edits: z.ZodArray<z.ZodDiscriminatedUnion<[z.ZodObject<{
        op: z.ZodLiteral<"set_runs">;
        paragraph: z.ZodString;
        revision: z.ZodNumber;
        runs: z.ZodArray<z.ZodObject<{
            run: z.ZodString;
            text: z.ZodString;
        }, z.core.$strict>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_section_break">;
        before: z.ZodOptional<z.ZodString>;
        after: z.ZodOptional<z.ZodString>;
        kind: z.ZodEnum<{
            continuous: "continuous";
            nextPage: "nextPage";
            oddPage: "oddPage";
            evenPage: "evenPage";
        }>;
    }, z.core.$strict>, z.ZodObject<{
        orientation: z.ZodOptional<z.ZodEnum<{
            portrait: "portrait";
            landscape: "landscape";
        }>>;
        pageWidth: z.ZodOptional<z.ZodNumber>;
        pageHeight: z.ZodOptional<z.ZodNumber>;
        margins: z.ZodOptional<z.ZodObject<{
            top: z.ZodOptional<z.ZodNumber>;
            bottom: z.ZodOptional<z.ZodNumber>;
            left: z.ZodOptional<z.ZodNumber>;
            right: z.ZodOptional<z.ZodNumber>;
            header: z.ZodOptional<z.ZodNumber>;
            footer: z.ZodOptional<z.ZodNumber>;
            gutter: z.ZodOptional<z.ZodNumber>;
        }, z.core.$strict>>;
        op: z.ZodLiteral<"set_section">;
        section: z.ZodNumber;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_paragraph_style">;
        paragraph: z.ZodString;
        style: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"set_language">;
        paragraph: z.ZodOptional<z.ZodString>;
        match: z.ZodOptional<z.ZodString>;
        style: z.ZodOptional<z.ZodString>;
        defaults: z.ZodOptional<z.ZodLiteral<true>>;
        lang: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        eastAsia: z.ZodOptional<z.ZodNullable<z.ZodString>>;
        bidi: z.ZodOptional<z.ZodNullable<z.ZodString>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"format_text">;
        match: z.ZodString;
        bold: z.ZodOptional<z.ZodBoolean>;
        italic: z.ZodOptional<z.ZodBoolean>;
        underline: z.ZodOptional<z.ZodBoolean>;
        strike: z.ZodOptional<z.ZodUnion<readonly [z.ZodBoolean, z.ZodEnum<{
            sngStrike: "sngStrike";
            dblStrike: "dblStrike";
            noStrike: "noStrike";
        }>]>>;
        verticalAlign: z.ZodOptional<z.ZodEnum<{
            superscript: "superscript";
            subscript: "subscript";
        }>>;
        color: z.ZodOptional<z.ZodUnion<readonly [z.ZodString, z.ZodObject<{
            themeColor: z.ZodEnum<{
                accent1: "accent1";
                accent2: "accent2";
                accent3: "accent3";
                accent4: "accent4";
                accent5: "accent5";
                accent6: "accent6";
                background1: "background1";
                text1: "text1";
                background2: "background2";
                text2: "text2";
                hyperlink: "hyperlink";
                dark1: "dark1";
                light1: "light1";
                dark2: "dark2";
                light2: "light2";
                followedHyperlink: "followedHyperlink";
            }>;
        }, z.core.$strict>]>>;
        highlight: z.ZodOptional<z.ZodEnum<{
            red: "red";
            green: "green";
            blue: "blue";
            black: "black";
            cyan: "cyan";
            darkBlue: "darkBlue";
            darkCyan: "darkCyan";
            darkGray: "darkGray";
            darkGreen: "darkGreen";
            darkMagenta: "darkMagenta";
            darkRed: "darkRed";
            darkYellow: "darkYellow";
            lightGray: "lightGray";
            magenta: "magenta";
            white: "white";
            yellow: "yellow";
        }>>;
        fontSizePt: z.ZodOptional<z.ZodNumber>;
        fontFamily: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"add_comment">;
        match: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"reply_comment">;
        comment: z.ZodString;
        author: z.ZodString;
        text: z.ZodString;
        date: z.ZodOptional<z.ZodPipe<z.ZodUnion<readonly [z.ZodString, z.ZodISODate]>, z.ZodTransform<string, string>>>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"resolve_comment">;
        comment: z.ZodString;
        done: z.ZodOptional<z.ZodBoolean>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"replace_comment_text">;
        comment: z.ZodString;
        find: z.ZodString;
        replace: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_comment">;
        comment: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_paragraph">;
        paragraph: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table">;
        after: z.ZodString;
        rows: z.ZodArray<z.ZodArray<z.ZodString>>;
        style: z.ZodOptional<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_table_row">;
        row: z.ZodString;
        position: z.ZodEnum<{
            before: "before";
            after: "after";
        }>;
        cells: z.ZodArray<z.ZodString>;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"delete_table_row">;
        row: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"merge_cells">;
        from: z.ZodString;
        to: z.ZodString;
    }, z.core.$strict>, z.ZodObject<{
        op: z.ZodLiteral<"insert_paragraphs">;
        after: z.ZodOptional<z.ZodString>;
        before: z.ZodOptional<z.ZodString>;
        paragraphs: z.ZodArray<z.ZodUnion<readonly [z.ZodObject<{
            text: z.ZodString;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>, z.ZodObject<{
            runs: z.ZodArray<z.ZodObject<{
                text: z.ZodString;
                bold: z.ZodOptional<z.ZodBoolean>;
                italic: z.ZodOptional<z.ZodBoolean>;
                underline: z.ZodOptional<z.ZodBoolean>;
            }, z.core.$strict>>;
            style: z.ZodOptional<z.ZodString>;
        }, z.core.$strict>]>>;
        runFormat: z.ZodOptional<z.ZodEnum<{
            anchor: "anchor";
            style: "style";
        }>>;
        list: z.ZodOptional<z.ZodEnum<{
            continue: "continue";
        }>>;
    }, z.core.$strict>], "op">>;
}, z.core.$strict>;
export type DocxAgentEdit = z.infer<typeof docxPlainEditSchema>;
export type DocxAgentBatch = z.infer<typeof docxPlainBatchSchema>;
export type DocxAgentEditInput = z.infer<typeof docxInputEditSchema>;
export type DocxAgentBatchInput = z.infer<typeof docxInputBatchSchema>;
/** What one edit did: its target ref, the resolved style, the formatted or commented range, the new comment ID, new paragraph refs, or whether the table went with its last row. */
export interface DocxEditOutcome {
    index: number;
    op: DocxAgentEdit['op'];
    ref?: string;
    style?: string;
    start?: number;
    end?: number;
    comment?: string;
    parentId?: string | null;
    done?: boolean;
    deleted?: string[];
    replacements?: number;
    refs?: Array<string | null>;
    deletedTable?: boolean;
    rowSpan?: number;
    colSpan?: number;
    /** format_text: paragraphs inside a table or content control left unformatted because saving them rewritten would drop content, by reason. */
    keptUnchanged?: Partial<Record<YrsKeptReason, number>>;
}
export {};
