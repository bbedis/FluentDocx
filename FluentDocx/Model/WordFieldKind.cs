namespace FluentDocx.Model;

/// <summary>
/// The kinds of Word field. The enum is public so it can grow
/// without a breaking change; only the implemented kinds are rendered
/// by the serializers.
/// </summary>
public enum WordFieldKind
{
    /// <summary>The <c>PAGE</c> field — the current page number.</summary>
    Page,

    /// <summary>The <c>NUMPAGES</c> field — the total number of pages.</summary>
    NumPages,

    /// <summary>The <c>DATE</c> field — the current date.</summary>
    Date,

    /// <summary>The <c>TIME</c> field — the current time.</summary>
    Time,

    /// <summary>The <c>AUTHOR</c> field — the document author.</summary>
    Author,

    /// <summary>The <c>TEMPLATE</c> field — the template used.</summary>
    Template,

    /// <summary>The <c>HYPERLINK</c> field — a hyperlink.</summary>
    Hyperlink,

    /// <summary>The <c>SAVEDATE</c> field — the last save date.</summary>
    SaveDate,

    /// <summary>The <c>PRINTDATE</c> field — the print date.</summary>
    PrintDate,

    /// <summary>The <c>CREATEDATE</c> field — the creation date.</summary>
    CreateDate,

    /// <summary>The <c>REVNUM</c> field — the revision number.</summary>
    RevisionNumber,

    /// <summary>The <c>TITLE</c> field — the document title.</summary>
    Title,

    /// <summary>The <c> SUBJECT</c> field — the document subject.</summary>
    Subject,

    /// <summary>The <c>KEYWORDS</c> field — document keywords.</summary>
    Keywords,

    /// <summary>The <c>COMMENTS</c> field — document comments.</summary>
    Comments,

    /// <summary>The <c>IF</c> field — conditional content.</summary>
    If,

    /// <summary>The <c>GOTO</c> field — navigation.</summary>
    Goto,

    /// <summary>The <c>REF</c> field — cross-reference.</summary>
    Ref,

    /// <summary>The <c>SEQ</c> field — sequence numbering.</summary>
    Seq,

    /// <summary>The <c>STYLEREF</c> field — style reference.</summary>
    StyleRef,

    /// <summary>The <c>PAGEREF</c> field — page reference.</summary>
    PageRef,

    /// <summary>The <c>MERGEFIELD</c> field — mail merge field.</summary>
    MergeField,

    /// <summary>The <c>SET</c> field — variable assignment.</summary>
    Set,

    /// <summary>The <c>CALCULATE</c> field — formula calculation.</summary>
    Calculate,

    /// <summary>The <c>FORMULA</c> field — formula calculation (alternative).</summary>
    Formula,

    /// <summary>The <c>TOC</c> field — table of contents.</summary>
    Toc,

    /// <summary>The <c>AUTOTEXT</c> field — AutoText entry.</summary>
    AutoText,
}
