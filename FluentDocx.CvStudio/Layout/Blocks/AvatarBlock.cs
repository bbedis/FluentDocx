using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders an avatar image inside a table cell with optional sizing.
/// </summary>
internal static class AvatarBlock
{
    /// <summary>
    /// Renders an avatar image and returns the WordElement.
    /// </summary>
    /// <param name="model">CV data model containing avatar info.</param>
    /// <param name="config">Layout config with avatar settings.</param>
    /// <returns>A WordImage element, or null if no avatar is available.</returns>
    public static WordImage? Render(CvDataModel model, CvLayoutConfig config)
    {
        if (!config.ShowAvatar)
            return null;

        if (!string.IsNullOrEmpty(model.AvatarPath))
        {
            return new WordImage(model.AvatarPath, config.AvatarSize);
        }

        if (model.AvatarBytes != null && !string.IsNullOrEmpty(model.AvatarFormat))
        {
            return new WordImage(model.AvatarBytes, model.AvatarFormat, config.AvatarSize, config.AvatarSize);
        }

        return null;
    }
}
