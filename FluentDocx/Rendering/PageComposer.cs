namespace FluentDocx.Rendering;

/// <summary>
/// One placed block: what goes on a page, where it starts, and — for a paragraph that
/// split across pages — which of its lines landed here. For a table, <see cref="FirstLine"/>
/// is the index of the row drawn here and <see cref="LineCount"/> is one: a row is the
/// atomic unit a table breaks on, and a repeat header reprints as its own placement.
/// </summary>
/// <param name="Block">The block being placed.</param>
/// <param name="Y">Where its content starts, in points from the top of the content box.</param>
/// <param name="FirstLine">For a paragraph: the index of its first line on this page. For a table: the index of the row.</param>
/// <param name="LineCount">For a paragraph: how many of its lines are on this page. For a table: one.</param>
internal sealed record PlacedBlock(LayoutBlock Block, double Y, int FirstLine, int LineCount);

/// <summary>
/// One composed page: its number, the blocks placed on it, in reading order, and the
/// section's box and chrome the page was composed in — a document that mixes portrait
/// and landscape sections carries each page its own.
/// </summary>
internal sealed class LaidPage
{
    /// <summary>The page's number, 1-based — what a PAGE field resolves to.</summary>
    public int PageNumber { get; init; }

    /// <summary>The placed blocks, in the order they were flowed.</summary>
    public IReadOnlyList<PlacedBlock> Placements { get; init; } = [];

    /// <summary>The geometry the section this page belongs to states.</summary>
    public PageGeometry Geometry { get; init; } = null!;

    /// <summary>The section's header, or null for none.</summary>
    public PageChrome? Header { get; init; }

    /// <summary>The section's footer, or null for none.</summary>
    public PageChrome? Footer { get; init; }
}

/// <summary>
/// Flows blocks into pages: the pagination pass over the model. A block flows down the
/// content box; when the next line would cross the bottom, the page ends. Word's rules,
/// simplified and recorded: a row is atomic (task 3 gives tables their rows), a
/// <see cref="PageBreakBlock"/> or a paragraph's <c>PageBreakBefore</c> is a hard break,
/// a kept group moves together when it fits and is laid out anyway when it cannot fit
/// an empty page, and a split paragraph obeys Word's widow and orphan control — two
/// lines over and two down, or the paragraph moves whole when it can.
/// </summary>
/// <remarks>
/// <para>
/// Every page is begun at the geometry and drawn under the chrome of the section it
/// belongs to: a break carries the next section's setup, and a section that states none
/// keeps what the flow has — the way Word's sections inherit it.
/// </para>
/// </remarks>
/// <remarks>
/// The composer decides <em>where</em> things go; the renderer decides <em>how</em> they
/// are painted. Nothing here names a Skia type, and nothing here paints.
/// </remarks>
internal sealed class PageComposer
{
    private readonly PageGeometry _initialGeometry;
    private readonly PageChrome? _initialHeader;
    private readonly PageChrome? _initialFooter;
    private PageGeometry _geometry;
    private PageChrome? _header;
    private PageChrome? _footer;
    private readonly List<LaidPage> _pages = new();
    private readonly List<PlacedBlock> _placements = new();
    private IReadOnlyList<LayoutBlock> _blocks = [];
    private double _cursorY;

    /// <summary>
    /// Creates a composer that flows into a <paramref name="geometry"/>'s content box,
    /// under the chrome the document's first section states.
    /// </summary>
    /// <param name="geometry">The page the blocks flow into.</param>
    /// <param name="header">The first section's header, or null for none.</param>
    /// <param name="footer">The first section's footer, or null for none.</param>
    /// <exception cref="ArgumentNullException"><paramref name="geometry"/> is null.</exception>
    public PageComposer(PageGeometry geometry, PageChrome? header = null, PageChrome? footer = null)
    {
        ArgumentNullException.ThrowIfNull(geometry);
        _initialGeometry = geometry;
        _initialHeader = header;
        _initialFooter = footer;
        _geometry = geometry;
        _header = header;
        _footer = footer;
    }

    /// <summary>
    /// Flows <paramref name="blocks"/> into pages. Composing twice on one composer
    /// starts over: the pages of the first composition are discarded.
    /// </summary>
    /// <param name="blocks">The blocks in document order.</param>
    /// <returns>The composed pages, at least one — an empty document is one blank page.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="blocks"/> is null.</exception>
    public IReadOnlyList<LaidPage> Compose(IReadOnlyList<LayoutBlock> blocks)
    {
        ArgumentNullException.ThrowIfNull(blocks);

        _pages.Clear();
        _placements.Clear();
        _cursorY = 0;
        _geometry = _initialGeometry;
        _header = _initialHeader;
        _footer = _initialFooter;
        _blocks = blocks;

        int index = 0;
        while (index < _blocks.Count)
        {
            var block = _blocks[index];

            if (block is PageBreakBlock breakBlock)
            {
                EndPage();

                // The break opens a new section: the pages after it are begun at the
                // geometry and drawn under the chrome that section states — a section
                // that states none keeps what the flow has, the way Word's sections
                // inherit the setup above them.
                if (breakBlock.Geometry is { } geometry)
                    _geometry = geometry;
                if (breakBlock.Header is not null)
                    _header = breakBlock.Header;
                if (breakBlock.Footer is not null)
                    _footer = breakBlock.Footer;

                index++;
                continue;
            }

            if (block is ParagraphBlock { PageBreakBefore: true } && PageHasContent)
                EndPage();

            // A paragraph whose whole content is the break carries nothing of its own:
            // the break ends the page and the paragraph leaves no line behind — the
            // way Word shows a document that breaks pages with a lone w:br.
            if (block is ParagraphBlock { PageBreakBefore: true } inkless && inkless.IsInkless)
            {
                index++;
                continue;
            }

            // A kept group: the paragraph itself when it states KeepLines, plus the
            // chain of paragraphs its KeepWithNext statements pull along.
            var group = CollectGroup(index);
            bool kept = group.Count > 1 || block is ParagraphBlock { KeepLines: true };

            if (kept && PageHasContent &&
                _cursorY + GroupFootprint(group) > _geometry.ContentHeight)
            {
                EndPage();
            }

            foreach (var member in group)
                PlaceSingle(member);

            index += group.Count;
        }

        // The page the flow ended on joins the document when it carries something — or
        // when the document is empty, because an empty document is one blank page. A
        // trailing section break does not leave a blank page behind it.
        if (PageHasContent || _pages.Count == 0)
            EndPage();

        return _pages;
    }

    /// <summary>Whether the current page carries anything yet.</summary>
    private bool PageHasContent => _placements.Count > 0 || _cursorY > 0;

    /// <summary>
    /// The group starting at <paramref name="start"/>: the block itself plus the chain
    /// of following paragraphs each one's <c>KeepWithNext</c> pulls along.
    /// </summary>
    private List<LayoutBlock> CollectGroup(int start)
    {
        var group = new List<LayoutBlock> { _blocks[start] };
        int index = start;
        while (index + 1 < _blocks.Count &&
               _blocks[index] is ParagraphBlock { KeepWithNext: true } &&
               // A section break ends the page whatever the keep statements say — the
               // chain stops at it rather than dragging it into the group.
               _blocks[index + 1] is not PageBreakBlock)
        {
            group.Add(_blocks[++index]);
        }

        return group;
    }

    /// <summary>
    /// The group's height on the page: every member's spacing, content and spacing,
    /// with the first member's space-before dropped when the group starts a blank page —
    /// Word does not add space above content at the top of a page.
    /// </summary>
    private double GroupFootprint(List<LayoutBlock> group)
    {
        double total = 0;
        for (int member = 0; member < group.Count; member++)
        {
            double spacingBefore = member == 0 && !PageHasContent ? 0 : group[member].SpacingBeforePt;
            total += spacingBefore + group[member].HeightPt + group[member].SpacingAfterPt;
        }

        return total;
    }

    /// <summary>Places one block, splitting a paragraph at its lines and a table at its rows when it must.</summary>
    private void PlaceSingle(LayoutBlock block)
    {
        switch (block)
        {
            case ParagraphBlock paragraph:
                PlaceParagraph(paragraph);
                break;
            case TableBlock table:
                PlaceTable(table);
                break;
            default:
                PlaceAtomic(block);
                break;
        }
    }

    /// <summary>
    /// Flows a table's rows: each row is the atomic unit the page breaks on, moving whole
    /// to the next page when it would cross the bottom. A repeat header reprints at the
    /// top of every continuation page. A row taller than the page is placed anyway — the
    /// way Word places content it cannot break — rather than looping forever.
    /// </summary>
    private void PlaceTable(TableBlock table)
    {
        var rows = table.Table.Rows;

        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            var row = rows[rowIndex];

            if (PageHasContent && _cursorY + row.Height > _geometry.ContentHeight)
            {
                EndPage();

                // The header reprints once per continuation page, above the row that
                // did not fit — but not above the table's own first row, which is there
                // already.
                if (table.Table.HasRepeatHeader && rowIndex > 0)
                {
                    _placements.Add(new PlacedBlock(table, _cursorY, 0, 1));
                    _cursorY += rows[0].Height;
                }
            }

            _placements.Add(new PlacedBlock(table, _cursorY, rowIndex, 1));
            _cursorY += row.Height;
        }
    }

    /// <summary>
    /// Flows a paragraph's lines down the page. A line that would cross the bottom ends
    /// the page and the rest continues on the next; the first line of a run is placed
    /// even when it overflows, so a line taller than the page cannot loop forever.
    /// A split obeys Word's widow and orphan control: two lines over and two down
    /// (<see cref="AdjustSplitForWidowOrphan"/>).
    /// </summary>
    private void PlaceParagraph(ParagraphBlock paragraph)
    {
        double spacingBefore = PageHasContent ? paragraph.SpacingBeforePt : 0;
        double runY = _cursorY + spacingBefore;
        int runStart = 0;
        int lineIndex = 0;

        _cursorY = runY;

        while (lineIndex < paragraph.Lines.Count)
        {
            double lineHeight = paragraph.Lines[lineIndex].Height;

            if (PageHasContent && _cursorY + lineHeight > _geometry.ContentHeight)
            {
                int splitAt = AdjustSplitForWidowOrphan(paragraph, runStart, lineIndex);

                if (splitAt != lineIndex)
                {
                    // The lines the split moved to the next page give their height
                    // back to the cursor.
                    for (int moved = splitAt; moved < lineIndex; moved++)
                        _cursorY -= paragraph.Lines[moved].Height;

                    lineIndex = splitAt;
                }

                // A run that has placed lines closes here; a run that has not placed a
                // line yet simply moves — the page keeps no empty trace of it.
                if (lineIndex > runStart)
                    _placements.Add(new PlacedBlock(paragraph, runY, runStart, lineIndex - runStart));

                EndPage();
                runStart = lineIndex;
                runY = 0;
                continue; // the line the split moved re-measures at the top of the new page
            }

            _cursorY += lineHeight;
            lineIndex++;
        }

        if (lineIndex > runStart)
            _placements.Add(new PlacedBlock(paragraph, runY, runStart, lineIndex - runStart));

        _cursorY += paragraph.SpacingAfterPt;
    }

    /// <summary>
    /// Word's widow and orphan control at a split: the next page carries at least two
    /// lines down and the page keeps at least two lines over, so a split never leaves a
    /// lone line behind it. When the paragraph cannot afford two and two — too short to
    /// split, or already mid-paragraph — and it fits a blank page, the whole paragraph
    /// moves; when it cannot fit one either, the split stands as the line-level flow
    /// made it (content taller than a page is placed as it must be). Returns the line
    /// the next page starts at.
    /// </summary>
    private int AdjustSplitForWidowOrphan(ParagraphBlock paragraph, int runStart, int lineIndex)
    {
        int keep = lineIndex - runStart;
        if (keep == 0)
            return lineIndex; // the run has placed nothing: the whole paragraph moves anyway

        int total = paragraph.Lines.Count;
        int remaining = total - lineIndex;

        // The paragraph moves whole when it is this paragraph's first run and it fits
        // a blank page — a run already split once cannot be pulled back.
        bool movesWhole = runStart == 0 && paragraph.HeightPt <= _geometry.ContentHeight;

        if (remaining < 2)
        {
            // A lone line would stand at the top of the next page (a widow): push the
            // split up so two lines go down, when the paragraph affords it.
            int adjusted = total - 2;
            if (adjusted >= runStart + 2)
                return adjusted;

            return movesWhole ? runStart : lineIndex;
        }

        if (keep < 2)
        {
            // A lone line would stand at the bottom of this page (an orphan): the
            // paragraph moves whole when it can.
            return movesWhole ? runStart : lineIndex;
        }

        return lineIndex;
    }

    /// <summary>
    /// Places a block that moves whole or not at all — a rule, an image, a table. When
    /// it cannot fit the page it is placed anyway, the way Word places content taller
    /// than a page rather than throwing.
    /// </summary>
    private void PlaceAtomic(LayoutBlock block)
    {
        double spacingBefore = PageHasContent ? block.SpacingBeforePt : 0;

        if (PageHasContent && _cursorY + spacingBefore + block.HeightPt > _geometry.ContentHeight)
        {
            EndPage();
            spacingBefore = 0;
        }

        _placements.Add(new PlacedBlock(block, _cursorY + spacingBefore, 0, 0));
        _cursorY += spacingBefore + block.HeightPt + block.SpacingAfterPt;
    }

    /// <summary>Closes the current page and starts a blank one.</summary>
    private void EndPage()
    {
        _pages.Add(new LaidPage
        {
            PageNumber = _pages.Count + 1,
            Placements = _placements.ToList(),
            Geometry = _geometry,
            Header = _header,
            Footer = _footer,
        });

        _placements.Clear();
        _cursorY = 0;
    }
}