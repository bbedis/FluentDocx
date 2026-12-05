using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout;

internal interface ILayoutRenderer
{
    void Render(CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements);
}
