using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace SlideSCI
{
    /// <summary>
    /// 通过形状标签保存放大图的关联。PowerPoint 没有通用的形状位置变更事件，
    /// 因此在 UI 线程定期检查当前页，让矩形跟随原图、重新取图并更新辅助线。
    /// </summary>
    internal sealed class ZoomGuideLineTracker : IDisposable
    {
        private const string TagPrefix = "SLIDESCI_ZOOM_LINK_";
        private readonly PowerPoint.Application application;
        private readonly Timer timer;
        private readonly List<TrackedGroup> groups = new List<TrackedGroup>();
        private readonly HashSet<string> cleanedOrphanGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private int cachedWindowHandle;
        private int cachedSlideId = -1;
        private int cachedShapeCount = -1;
        private DateTime nextDiscovery = DateTime.MinValue;
        private bool updating;
        private bool disposed;
        private int suspensionCount;
        private string lastError;

        public ZoomGuideLineTracker(PowerPoint.Application application)
        {
            this.application = application ?? throw new ArgumentNullException(nameof(application));
            application.WindowSelectionChange += OnSelectionChanged;
            timer = new Timer { Interval = 250 };
            timer.Tick += (sender, e) => UpdateActiveSlide();
            timer.Start();
        }

        // 标签随演示文稿保存；用关联键而不是 Shape.Id，复制整页后仍能重新找到对象。
        public static string Attach(PowerPoint.Shape picture, PowerPoint.Shape marker, PowerPoint.Shape zoom,
            IList<PowerPoint.Shape> guides, ZoomGuideLineExtent extent, ZoomImagePlacement placement,
            ZoomImageSelection options = null, string name = null)
        {
            string key = TagPrefix + Guid.NewGuid().ToString("N").ToUpperInvariant();
            var taggedShapes = new List<PowerPoint.Shape>();
            try
            {
                AddTag(picture, key, "SOURCE", taggedShapes);
                AddTag(marker, key, MarkerAnchor.Capture(new GeometryState(picture, marker, zoom)).ToMetadata(),
                    taggedShapes);
                AddTag(zoom, key, options == null ? "ZOOM" : ZoomImageSettingsCodec.Serialize(options, name), taggedShapes);
                for (int i = 0; i < guides.Count; i++)
                {
                    string metadata = string.Format(CultureInfo.InvariantCulture, "GUIDE;{0};{1};{2}",
                        i, (int)extent, (int)placement);
                    AddTag(guides[i], key, metadata, taggedShapes);
                }
            }
            catch
            {
                // 生成失败时不在用户原有的图片或矩形上留下半成品关联。
                foreach (PowerPoint.Shape shape in taggedShapes)
                {
                    try { shape.Tags.Delete(key); }
                    catch (Exception ex) { Debug.WriteLine($"清理放大图关联失败: {ex.Message}"); }
                }
                throw;
            }
            return key;
        }

        public void RefreshNow() => UpdateActiveSlide(true);

        public IDisposable Suspend()
        {
            suspensionCount++;
            return new Suspension(() => { suspensionCount--; InvalidateCache(); });
        }

        private sealed class Suspension : IDisposable
        {
            private Action release;
            public Suspension(Action release) { this.release = release; }
            public void Dispose() { Action action = release; release = null; action?.Invoke(); }
        }

        public static IList<ZoomImageExistingObjects> ReadExisting(PowerPoint.Slide slide, PowerPoint.Shape picture)
        {
            var discovered = DiscoverSlideLinks(slide);
            var result = new List<ZoomImageExistingObjects>();
            var reservedNames = new HashSet<string>(discovered.Values.Where(group => group.Picture != null &&
                group.Picture.Id == picture.Id && !string.IsNullOrEmpty(group.DisplayName)).Select(group => group.DisplayName));
            var assignedNames = new HashSet<string>();
            var source = new RectangleF(picture.Left, picture.Top, picture.Width, picture.Height);
            foreach (var item in discovered.OrderBy(pair => pair.Value.Zoom == null ? int.MaxValue : pair.Value.Zoom.Id))
            {
                GroupBuilder group = item.Value;
                if (group.Ambiguous || group.HasGroupedShapes || group.Picture == null ||
                    group.Picture.Id != picture.Id || group.Marker == null || group.Zoom == null) continue;
                PowerPoint.Shape marker = group.Marker, zoom = group.Zoom;
                ZoomImageSelection saved = group.ZoomSettings;
                ZoomImageSelection options = ReadCurrentOptions(picture, marker, zoom, group.Guides, saved);
                var zoomRegion = new RectangleF((zoom.Left - picture.Left) / picture.Width,
                    (zoom.Top - picture.Top) / picture.Height, zoom.Width / picture.Width, zoom.Height / picture.Height);
                string name = group.DisplayName;
                if (string.IsNullOrEmpty(name) || assignedNames.Contains(name))
                {
                    int number = 1;
                    while (reservedNames.Contains($"放大图 {number}") || assignedNames.Contains($"放大图 {number}")) number++;
                    name = $"放大图 {number}";
                }
                assignedNames.Add(name);
                var entry = new ZoomImageEntry(item.Key, name, options, zoomRegion, zoom.Rotation);
                entry.PreviewScaleBarSettings = ScaleBarService.ReadSettings(zoom);
                result.Add(new ZoomImageExistingObjects(item.Key, marker, zoom,
                    group.Guides.Select(guide => guide.Shape).ToArray(), entry, false,
                    !ZoomImageSettingsCodec.SameCrop(saved, options)));
            }
            result.Sort((first, second) => first.Entry.DisplayOrder.CompareTo(second.Entry.DisplayOrder));
            return result;
        }

        private static ZoomImageSelection ReadCurrentOptions(PowerPoint.Shape picture, PowerPoint.Shape marker,
            PowerPoint.Shape zoom, IList<Guide> guides, ZoomImageSelection saved)
        {
            var source = new RectangleF(picture.Left, picture.Top, picture.Width, picture.Height);
            var markerBounds = new RectangleF(marker.Left, marker.Top, marker.Width, marker.Height);
            RectangleF region = ZoomImageGeometry.GetRelativeRegion(source, picture.Rotation, markerBounds);
            Office.MsoLineDashStyle dash = marker.Line.DashStyle;
            if (dash == Office.MsoLineDashStyle.msoLineDashStyleMixed) dash = Office.MsoLineDashStyle.msoLineSolid;
            bool useColor = saved?.UseRectangleColorForZoomImage ??
                (zoom.Line.Visible == Office.MsoTriState.msoTrue && zoom.Line.ForeColor.RGB == marker.Line.ForeColor.RGB);
            ZoomImagePlacement placement = saved?.Placement ?? (guides.Count > 0
                ? guides[0].InitialPlacement : ZoomImageGeometry.GetRelativePlacement(source,
                    new RectangleF(zoom.Left, zoom.Top, zoom.Width, zoom.Height), ZoomImagePlacement.Right));
            ScaleBarSettings scaleBar = ScaleBarService.ReadSettings(zoom);
            return new ZoomImageSelection(region, ColorTranslator.FromOle(marker.Line.ForeColor.RGB),
                Math.Max(0.01f, marker.Line.Weight), ZoomImageGeometry.GetDrawingDashStyle(dash),
                useColor, saved?.AddGuideLines ?? guides.Count > 0, placement,
                marker.Rotation - picture.Rotation, false, dash,
                saved?.GuideLineExtent ?? (guides.Count > 0 ? guides[0].Extent : ZoomGuideLineExtent.AcrossImages),
                scaleBar?.LengthMicrometers ?? saved?.ScaleBarLengthMicrometers,
                scaleBar?.ShowText ?? saved?.ScaleBarShowText);
        }

        /// <summary>直接对副本求交，不切换用户选区；生成失败只清理本次创建的对象。</summary>
        internal static PowerPoint.Shape CreateCrop(PowerPoint.Slide slide, PowerPoint.Shape picture,
            PowerPoint.Shape marker)
        {
            var before = new HashSet<int>(slide.Shapes.Cast<PowerPoint.Shape>().Select(shape => shape.Id));
            bool completed = false;
            try
            {
                PowerPoint.Shape pictureCopy = ScaleBarService.DuplicateContent(picture);
                RemoveCopiedLinks(pictureCopy);
                pictureCopy.Left = picture.Left;
                pictureCopy.Top = picture.Top;
                PowerPoint.Shape mask = marker.Duplicate()[1];
                RemoveCopiedLinks(mask);
                mask.Left = marker.Left;
                mask.Top = marker.Top;
                // 复制和取消编组后按 ID 查找当前集合下标，避免层级位置越界或形状重名。
                ScaleBarService.RangeByIds(slide, new[] { pictureCopy, mask })
                    .MergeShapes(Office.MsoMergeCmd.msoMergeIntersect, pictureCopy);
                PowerPoint.Shape[] created = slide.Shapes.Cast<PowerPoint.Shape>()
                    .Where(shape => !before.Contains(shape.Id)).ToArray();
                if (created.Length != 1 || created[0].Width <= 0 || created[0].Height <= 0)
                    throw new InvalidOperationException("放大矩形与原图没有有效的图片相交区域。");
                RemoveCopiedLinks(created[0]);
                ScaleBarService.SetCropFov(picture, created[0]);
                completed = true;
                return created[0];
            }
            finally
            {
                if (!completed)
                {
                    foreach (PowerPoint.Shape shape in slide.Shapes.Cast<PowerPoint.Shape>()
                        .Where(shape => !before.Contains(shape.Id)).ToArray())
                    {
                        try { shape.Delete(); }
                        catch (Exception ex) { Debug.WriteLine($"清理放大图取图副本失败: {ex.Message}"); }
                    }
                }
            }
        }

        public static void RemoveLink(string key, PowerPoint.Shape picture, PowerPoint.Shape marker,
            PowerPoint.Shape zoom, IEnumerable<PowerPoint.Shape> guides)
        {
            var shapes = new List<PowerPoint.Shape> { picture, marker, zoom };
            if (guides != null) shapes.AddRange(guides);
            foreach (PowerPoint.Shape shape in shapes)
                if (shape != null) shape.Tags.Delete(key);
        }

        private static void AddTag(PowerPoint.Shape shape, string key, string value,
            List<PowerPoint.Shape> taggedShapes)
        {
            taggedShapes.Add(shape);
            shape.Tags.Add(key, value);
        }

        public static void RemoveCopiedLinks(PowerPoint.Shape shape)
        {
            PowerPoint.Tags tags = shape.Tags;
            for (int i = tags.Count; i >= 1; i--)
            {
                string key = tags.Name(i);
                if (key.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase)) tags.Delete(key);
            }
        }

        public void InvalidateCache() => nextDiscovery = DateTime.MinValue;

        private void OnSelectionChanged(PowerPoint.Selection selection)
        {
            InvalidateCache();
            UpdateActiveSlide();
        }

        private void UpdateActiveSlide(bool force = false)
        {
            // 拖动期间不争用 PowerPoint 的编辑操作；放开鼠标后在下一次检查中更新。
            if (disposed || updating || suspensionCount > 0 || (!force && Control.MouseButtons != MouseButtons.None)) return;
            updating = true;
            try
            {
                PowerPoint.DocumentWindow window = application.ActiveWindow;
                if (window == null || (window.View.Type != PowerPoint.PpViewType.ppViewNormal &&
                    window.View.Type != PowerPoint.PpViewType.ppViewSlide))
                {
                    ClearCache();
                    return;
                }
                var slide = window.View.Slide as PowerPoint.Slide;
                if (slide == null) return;
                if (window.HWND != cachedWindowHandle || slide.SlideID != cachedSlideId)
                {
                    ClearCache();
                    cachedWindowHandle = window.HWND;
                    cachedSlideId = slide.SlideID;
                }
                int count = slide.Shapes.Count;
                if (count != cachedShapeCount || DateTime.UtcNow >= nextDiscovery)
                {
                    DiscoverGroups(slide);
                    cachedShapeCount = slide.Shapes.Count;
                    nextDiscovery = DateTime.UtcNow.AddSeconds(2);
                }
                // 文字编辑和组合内选择期间不替换对象，避免打断正在进行的编辑。
                PowerPoint.Selection selection = window.Selection;
                bool canRefreshImage = selection.Type != PowerPoint.PpSelectionType.ppSelectionText &&
                    !(selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes && selection.HasChildShapeRange);
                foreach (TrackedGroup group in groups) UpdateGroup(group, slide, canRefreshImage);
                lastError = null;
            }
            catch (Exception ex)
            {
                // 对象删除、文稿关闭或 Office 暂时繁忙时，下次重新发现关联，不打断编辑。
                InvalidateCache();
                if (lastError != ex.Message)
                {
                    Debug.WriteLine($"自动更新放大图失败: {ex.Message}");
                    lastError = ex.Message;
                }
            }
            finally { updating = false; }
        }

        private void DiscoverGroups(PowerPoint.Slide slide)
        {
            var discovered = DiscoverSlideLinks(slide);
            var previous = new Dictionary<string, TrackedGroup>(StringComparer.OrdinalIgnoreCase);
            foreach (TrackedGroup group in groups) previous[group.Key] = group;
            // 旧版可能让多个放大图共用一个矩形；仍有放大图使用时保留它。
            // 提前保存 ID，避免多个已删除的放大图共享同一矩形时访问失效的 COM 对象。
            var markerIdsByGroup = discovered.Values.Where(builder => builder.Marker != null)
                .ToDictionary(builder => builder, builder => builder.Marker.Id);
            var liveMarkerIds = new HashSet<int>(markerIdsByGroup.Where(pair => pair.Key.Zoom != null)
                .Select(pair => pair.Value));
            var deletedMarkerIds = new HashSet<int>();
            var updated = new List<TrackedGroup>();
            foreach (var entry in discovered)
            {
                GroupBuilder builder = entry.Value;
                // 同一页粘贴整个关联组可能保留重复标签；有歧义时不把线连到另一组图片。
                if (builder.Ambiguous) continue;
                string orphanKey = string.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}",
                    cachedWindowHandle, cachedSlideId, entry.Key);
                if (builder.Zoom == null)
                {
                    // 放大图已删除，清理对应矩形与辅助线，保留原图。
                    // 每次删除只清理一次，避免用户撤销恢复对象后又被立即删除。
                    if ((builder.Marker != null || builder.Guides.Count > 0) &&
                        !cleanedOrphanGroups.Contains(orphanKey))
                    {
                        foreach (Guide guide in builder.Guides) guide.Shape.Delete();
                        if (builder.Marker != null)
                        {
                            int markerId = markerIdsByGroup[builder];
                            if (!liveMarkerIds.Contains(markerId) && deletedMarkerIds.Add(markerId))
                                builder.Marker.Delete();
                        }
                        cleanedOrphanGroups.Add(orphanKey);
                    }
                    continue;
                }
                else cleanedOrphanGroups.Remove(orphanKey);
                // 组合内的局部坐标不能直接套用幻灯片坐标；仍识别标签，避免把分组误判为删除。
                if (builder.Picture == null || builder.Marker == null || builder.HasGroupedShapes) continue;
                var group = new TrackedGroup(entry.Key, builder);
                if (previous.TryGetValue(entry.Key, out TrackedGroup old) && group.HasSameShapes(old))
                {
                    group.LastState = old.LastState;
                    group.PendingMarkerUpdate = old.PendingMarkerUpdate;
                    group.NextCropAttempt = old.NextCropAttempt;
                }
                updated.Add(group);
            }
            groups.Clear();
            groups.AddRange(updated);
        }

        private static Dictionary<string, GroupBuilder> DiscoverSlideLinks(PowerPoint.Slide slide)
        {
            var discovered = new Dictionary<string, GroupBuilder>(StringComparer.OrdinalIgnoreCase);
            // 保留原来的深度优先顺序，避免嵌套组合在定时扫描时耗尽 Office 线程栈。
            var pending = new Stack<PowerPoint.Shape>();
            foreach (PowerPoint.Shape root in slide.Shapes)
            {
                pending.Push(root);
                while (pending.Count > 0)
                {
                    PowerPoint.Shape shape = pending.Pop();
                    DiscoverShapeLinks(shape, shape != root, discovered);
                    if (shape.Type != Office.MsoShapeType.msoGroup || ScaleBarService.IsScaleGroup(shape)) continue;
                    var children = shape.GroupItems;
                    for (int i = children.Count; i >= 1; i--) pending.Push(children[i]);
                }
            }
            return discovered;
        }

        private static void DiscoverShapeLinks(PowerPoint.Shape shape, bool inGroup,
            Dictionary<string, GroupBuilder> discovered)
        {
            PowerPoint.Tags tags = shape.Tags;
            for (int i = 1; i <= tags.Count; i++)
            {
                string key = tags.Name(i);
                if (!key.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                if (!discovered.TryGetValue(key, out GroupBuilder builder))
                {
                    builder = new GroupBuilder();
                    discovered.Add(key, builder);
                }
                builder.Add(shape, tags.Value(i));
                builder.HasGroupedShapes |= inGroup;
            }
        }

        private void UpdateGroup(TrackedGroup group, PowerPoint.Slide slide, bool canRefreshImage)
        {
            var state = new GeometryState(group.Picture, group.Marker, group.Zoom);
            state = SynchronizeMarker(group, state);
            // 独立于辅助线和几何缓存检查取图区域，关闭辅助线或上次取图失败也能更新。
            if (canRefreshImage) state = RefreshZoomImage(group, slide, state);
            if (group.LastState != null && state.EqualsGeometry(group.LastState)) return;
            if (group.Guides.Count == 0)
            {
                group.LastState = state;
                return;
            }
            ZoomImagePlacement placement = ZoomImageGeometry.GetRelativePlacement(state.PictureBounds,
                state.ZoomBounds, group.Guides[0].InitialPlacement);
            PointF[] endpoints = ZoomImageGeometry.GetGuideEndpoints(
                ZoomImageGeometry.GetCorners(state.MarkerBounds, state.MarkerRotation),
                ZoomImageGeometry.GetCorners(state.ZoomBounds, state.ZoomRotation), placement);
            foreach (Guide guide in group.Guides)
            {
                PointF start = endpoints[guide.Index * 2], end = endpoints[guide.Index * 2 + 1];
                bool visible = guide.Extent != ZoomGuideLineExtent.InsideSourceImage ||
                    ZoomImageGeometry.TryClipLineToRectangle(start, end, state.PictureBounds,
                        state.PictureRotation, out start, out end);
                visible = visible && (Math.Abs(end.X - start.X) > 0.0001f ||
                    Math.Abs(end.Y - start.Y) > 0.0001f);
                if (visible) SetLineEndpoints(guide.Shape, start, end);
                Office.MsoTriState visibility = visible ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
                if (guide.Shape.Visible != visibility) guide.Shape.Visible = visibility;
            }
            // 全部完成才记下状态；COM 操作中断时，下次可重试未完成的部分。
            group.LastState = state;
        }

        private GeometryState RefreshZoomImage(TrackedGroup group, PowerPoint.Slide slide, GeometryState state)
        {
            RectangleF region = ZoomImageGeometry.GetRelativeRegion(state.PictureBounds,
                state.PictureRotation, state.MarkerBounds);
            ZoomImageSelection current = ZoomImageEntry.WithRegion(group.ZoomSettings, region,
                state.MarkerRotation - state.PictureRotation, false);
            if ((ZoomImageSettingsCodec.SameCrop(group.ZoomSettings, current) &&
                 ScaleBarService.HasCurrentCalibration(group.Picture, group.Zoom)) ||
                DateTime.UtcNow < group.NextCropAttempt ||
                !ZoomImageGeometry.HasOverlap(state.PictureBounds, state.PictureRotation,
                    state.MarkerBounds, state.MarkerRotation)) return state;

            PowerPoint.Shape oldZoom = group.Zoom;
            PowerPoint.Shape replacement = null;
            var scaleObjects = new List<PowerPoint.Shape>();
            bool committed = false;
            try
            {
                current = ReadCurrentOptions(group.Picture, group.Marker, group.Zoom, group.Guides, group.ZoomSettings);
                PowerPoint.Selection selection = application.ActiveWindow.Selection;
                PowerPoint.Shape[] selected = selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes
                    ? selection.ShapeRange.Cast<PowerPoint.Shape>().ToArray() : new PowerPoint.Shape[0];
                int oldId = oldZoom.Id;
                bool[] selectedZoom = selected.Select(shape => shape.Id == oldId).ToArray();
                bool restoreSelection = selectedZoom.Any(isZoom => isZoom);

                replacement = CreateCrop(slide, group.Picture, group.Marker);
                scaleObjects.Add(replacement);
                ImageFieldOfView cropFov = ScaleBarService.ReadFov(replacement, false);
                ScaleBarSettings scaleSettings = ScaleBarService.ReadSettings(oldZoom)?.Copy();
                RectangleF bounds = state.ZoomBounds;
                // 保留原有位置及主要尺寸；宽高比随新区域变化，避免把新取图拉伸变形。
                if (current.Placement == ZoomImagePlacement.Left || current.Placement == ZoomImagePlacement.Right)
                    bounds.Width = bounds.Height * replacement.Width / replacement.Height;
                else bounds.Height = bounds.Width * replacement.Height / replacement.Width;
                SetMarkerBounds(replacement, bounds, state.ZoomRotation);
                replacement.LockAspectRatio = oldZoom.LockAspectRatio;
                replacement.Name = oldZoom.Name;
                replacement.AlternativeText = oldZoom.AlternativeText;
                if (cropFov != null) ScaleBarService.WriteFov(replacement, cropFov);
                replacement.Title = oldZoom.Title;
                replacement.Visible = oldZoom.Visible;
                CopyZoomOutline(oldZoom, replacement);
                for (int i = 1; i <= oldZoom.Tags.Count; i++)
                    if (!oldZoom.Tags.Name(i).StartsWith("SLIDESCI_SCALE_", StringComparison.OrdinalIgnoreCase) &&
                        !oldZoom.Tags.Name(i).StartsWith("SLIDESCI_FOV_", StringComparison.OrdinalIgnoreCase))
                        replacement.Tags.Add(oldZoom.Tags.Name(i), oldZoom.Tags.Value(i));
                if (scaleSettings != null)
                {
                    scaleSettings = ScaleBarService.FitZoomSettings(replacement, scaleSettings,
                        current.ScaleBarLengthMicrometers, current.ScaleBarShowText);
                    current = ZoomImageEntry.WithScaleBar(current, scaleSettings);
                    replacement = ScaleBarService.Add(slide, replacement, scaleSettings, scaleObjects);
                }
                replacement.Name = oldZoom.Name;
                replacement.Tags.Add(group.Key, ZoomImageSettingsCodec.Serialize(current, group.DisplayName));
                // 放到旧图正上方，删除旧图后即占据旧图的层级。
                int targetPosition = oldZoom.ZOrderPosition + 1;
                while (replacement.ZOrderPosition > targetPosition)
                    replacement.ZOrder(Office.MsoZOrderCmd.msoSendBackward);
                int replacementId = replacement.Id;

                // 新取图与元数据均完成后才删除旧图；此前任何失败都保留原有放大图。
                ScaleBarService.DeleteWithAnnotations(slide, oldZoom);
                group.ReplaceZoom(replacement, replacementId, current);
                committed = true;
                if (restoreSelection)
                {
                    try
                    {
                        for (int i = 0; i < selected.Length; i++)
                        {
                            PowerPoint.Shape shape = selectedZoom[i] ? replacement : selected[i];
                            shape.Select(i == 0 ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse);
                        }
                    }
                    catch (Exception ex) { Debug.WriteLine($"恢复放大图选区失败: {ex.Message}"); }
                }
                return new GeometryState(group.Picture, group.Marker, group.Zoom);
            }
            catch
            {
                // Office 暂时繁忙时稍后重试，避免每个计时周期都生成副本。
                group.NextCropAttempt = DateTime.UtcNow.AddSeconds(1);
                throw;
            }
            finally
            {
                if (!committed)
                    foreach (PowerPoint.Shape shape in scaleObjects.AsEnumerable().Reverse()) ScaleBarService.TryDelete(shape);
            }
        }

        internal static void CopyZoomOutline(PowerPoint.Shape source, PowerPoint.Shape target)
        {
            source = ScaleBarService.Content(source);
            target = ScaleBarService.Content(target);
            var sourceLine = source.Line;
            var targetLine = target.Line;
            Office.MsoTriState visibility = sourceLine.Visible;
            // 求交结果可能继承原图的“无轮廓”。先启用并设置线型，最后恢复颜色，
            // 避免启用轮廓或改变样式时覆盖已经写入的颜色。
            targetLine.Visible = Office.MsoTriState.msoTrue;
            targetLine.Style = sourceLine.Style;
            targetLine.DashStyle = sourceLine.DashStyle;
            targetLine.Weight = sourceLine.Weight;
            targetLine.Transparency = sourceLine.Transparency;
            CopyZoomOutlineColor(sourceLine.BackColor, targetLine.BackColor);
            CopyZoomOutlineColor(sourceLine.ForeColor, targetLine.ForeColor);
            if (visibility == Office.MsoTriState.msoFalse) targetLine.Visible = visibility;
        }

        private static void CopyZoomOutlineColor(PowerPoint.ColorFormat source, PowerPoint.ColorFormat target)
        {
            // 主题色不能只保存 RGB，否则会失去主题及明暗变换信息。
            Office.MsoThemeColorIndex theme = source.ObjectThemeColor;
            if ((int)theme > 0) target.ObjectThemeColor = theme;
            else target.RGB = source.RGB;
            target.TintAndShade = source.TintAndShade;
            target.Brightness = source.Brightness;
        }

        private static GeometryState SynchronizeMarker(TrackedGroup group, GeometryState state)
        {
            MarkerAnchor anchor = group.Anchor;
            if (anchor == null)
            {
                // 兼容旧版只有 MARKER 角色的关联，从当前坐标建立跟随基准。
                SaveMarkerAnchor(group, state);
                return state;
            }

            RectangleF oldMarker = anchor.GetMarkerBounds(anchor.PictureBounds, anchor.PictureRotation);
            float oldRotation = anchor.PictureRotation + anchor.RotationOffset;
            bool sourceChanged = !SameBounds(state.PictureBounds, anchor.PictureBounds) ||
                !SameRotation(state.PictureRotation, anchor.PictureRotation);
            bool markerUnchanged = SameBounds(state.MarkerBounds, oldMarker) &&
                SameRotation(state.MarkerRotation, oldRotation);

            if (group.PendingMarkerUpdate || (sourceChanged && markerUnchanged))
            {
                // 先记下待完成状态，Office 繁忙导致操作中断时，下次仍按同一基准重试。
                group.PendingMarkerUpdate = true;
                SetMarkerBounds(group.Marker, anchor.GetMarkerBounds(state.PictureBounds, state.PictureRotation),
                    state.PictureRotation + anchor.RotationOffset);
                state = new GeometryState(group.Picture, group.Marker, group.Zoom);
                SaveMarkerAnchor(group, state);
            }
            else if (sourceChanged || !markerUnchanged)
            {
                // 用户同时移动了原图与矩形，或单独编辑了矩形：直接接受当前位置，
                // 不再叠加原图的位移，并用新的相对位置作为以后跟随的基准。
                SaveMarkerAnchor(group, state);
            }
            return state;
        }

        private static void SaveMarkerAnchor(TrackedGroup group, GeometryState state)
        {
            MarkerAnchor anchor = MarkerAnchor.Capture(state);
            group.Marker.Tags.Add(group.Key, anchor.ToMetadata());
            group.Anchor = anchor;
            group.PendingMarkerUpdate = false;
        }

        private static void SetMarkerBounds(PowerPoint.Shape marker, RectangleF bounds, float rotation)
        {
            Office.MsoTriState aspect = marker.LockAspectRatio;
            marker.LockAspectRatio = Office.MsoTriState.msoFalse;
            try
            {
                marker.Width = bounds.Width;
                marker.Height = bounds.Height;
                marker.Rotation = (rotation % 360 + 360) % 360;
                marker.Left = bounds.Left;
                marker.Top = bounds.Top;
            }
            finally { marker.LockAspectRatio = aspect; }
        }

        private static bool SameBounds(RectangleF first, RectangleF second) =>
            Math.Abs(first.X - second.X) < 0.001f && Math.Abs(first.Y - second.Y) < 0.001f &&
            Math.Abs(first.Width - second.Width) < 0.001f && Math.Abs(first.Height - second.Height) < 0.001f;

        private static bool SameRotation(float first, float second)
        {
            float difference = Math.Abs((first - second) % 360);
            return Math.Min(difference, 360 - difference) < 0.001f;
        }

        private static void SetLineEndpoints(PowerPoint.Shape line, PointF start, PointF end)
        {
            float dx = end.X - start.X, dy = end.Y - start.Y;
            float width = (float)Math.Sqrt(dx * dx + dy * dy);
            if (width < 0.0001f) return;
            float rotation = (float)((Math.Atan2(dy, dx) * 180 / Math.PI + 360) % 360);
            float left = (start.X + end.X - width) / 2f;
            float top = (start.Y + end.Y) / 2f;
            // 不替换线对象，保留用户修改的颜色、线宽、线型、层级及形状标签。
            if (Math.Abs(line.Left - left) < 0.001f && Math.Abs(line.Top - top) < 0.001f &&
                Math.Abs(line.Width - width) < 0.001f && Math.Abs(line.Height) < 0.001f &&
                Math.Abs(line.Rotation - rotation) < 0.001f) return;
            line.LockAspectRatio = Office.MsoTriState.msoFalse;
            line.Rotation = 0;
            line.Width = width;
            line.Height = 0;
            line.Rotation = rotation;
            line.Left = left;
            line.Top = top;
        }

        private void ClearCache()
        {
            groups.Clear();
            cachedSlideId = -1;
            cachedWindowHandle = 0;
            cachedShapeCount = -1;
            InvalidateCache();
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            timer.Stop();
            timer.Dispose();
            application.WindowSelectionChange -= OnSelectionChanged;
            ClearCache();
            cleanedOrphanGroups.Clear();
        }

        private sealed class Guide
        {
            public PowerPoint.Shape Shape { get; }
            public int ShapeId { get; }
            public int Index { get; }
            public ZoomGuideLineExtent Extent { get; }
            public ZoomImagePlacement InitialPlacement { get; }

            public Guide(PowerPoint.Shape shape, int index, ZoomGuideLineExtent extent, ZoomImagePlacement placement)
            {
                Shape = shape;
                ShapeId = shape.Id;
                Index = index;
                Extent = extent;
                InitialPlacement = placement;
            }
        }

        private sealed class GroupBuilder
        {
            public PowerPoint.Shape Picture;
            public PowerPoint.Shape Marker;
            public PowerPoint.Shape Zoom;
            public bool Ambiguous;
            public bool HasGroupedShapes;
            public MarkerAnchor Anchor;
            public ZoomImageSelection ZoomSettings;
            public string DisplayName;
            public readonly List<Guide> Guides = new List<Guide>();

            public void Add(PowerPoint.Shape shape, string metadata)
            {
                switch (metadata)
                {
                    case "SOURCE": SetRole(ref Picture, shape); return;
                    case "MARKER": SetRole(ref Marker, shape); return;
                    case "ZOOM": SetRole(ref Zoom, shape); return;
                }
                string[] parts = metadata.Split(';');
                if (parts.Length > 1 && parts[0] == "ZOOM")
                {
                    SetRole(ref Zoom, shape);
                    ZoomSettings = ZoomImageSettingsCodec.Parse(parts);
                    DisplayName = ZoomImageSettingsCodec.ReadName(parts);
                    return;
                }
                if (parts.Length > 1 && parts[0] == "MARKER")
                {
                    SetRole(ref Marker, shape);
                    Anchor = MarkerAnchor.Parse(parts);
                    return;
                }
                if (parts.Length == 4 && parts[0] == "GUIDE" &&
                    int.TryParse(parts[1], out int index) && index >= 0 && index < 2 &&
                    int.TryParse(parts[2], out int extent) && Enum.IsDefined(typeof(ZoomGuideLineExtent), extent) &&
                    int.TryParse(parts[3], out int placement) && Enum.IsDefined(typeof(ZoomImagePlacement), placement))
                {
                    Guides.Add(new Guide(shape, index, (ZoomGuideLineExtent)extent, (ZoomImagePlacement)placement));
                }
            }

            private void SetRole(ref PowerPoint.Shape role, PowerPoint.Shape shape)
            {
                if (role != null) Ambiguous = true;
                else role = shape;
            }
        }

        private sealed class TrackedGroup
        {
            public string Key { get; }
            public PowerPoint.Shape Picture { get; }
            public PowerPoint.Shape Marker { get; }
            public PowerPoint.Shape Zoom { get; private set; }
            private readonly int pictureId;
            private readonly int markerId;
            private int zoomId;
            public List<Guide> Guides { get; }
            public GeometryState LastState { get; set; }
            public MarkerAnchor Anchor { get; set; }
            public bool PendingMarkerUpdate { get; set; }
            public ZoomImageSelection ZoomSettings { get; private set; }
            public string DisplayName { get; }
            public DateTime NextCropAttempt { get; set; }

            public TrackedGroup(string key, GroupBuilder builder)
            {
                Key = key;
                Picture = builder.Picture;
                Marker = builder.Marker;
                Zoom = builder.Zoom;
                pictureId = Picture.Id;
                markerId = Marker.Id;
                zoomId = Zoom?.Id ?? 0;
                Guides = builder.Guides;
                Anchor = builder.Anchor;
                DisplayName = builder.DisplayName;
                ZoomSettings = builder.ZoomSettings;
                if (ZoomSettings == null || ZoomSettings.Region.Width <= 0 || ZoomSettings.Region.Height <= 0)
                {
                    // 旧版没有保存取图区域时，用原有矩形基准初始化，随后也能自动取图。
                    ZoomSettings = ReadCurrentOptions(Picture, Marker, Zoom, Guides, ZoomSettings);
                    if (Anchor != null)
                        ZoomSettings = ZoomImageEntry.WithRegion(ZoomSettings, Anchor.Region, Anchor.RotationOffset, false);
                    Zoom.Tags.Add(Key, ZoomImageSettingsCodec.Serialize(ZoomSettings, DisplayName));
                }
            }

            public void ReplaceZoom(PowerPoint.Shape zoom, int id, ZoomImageSelection settings)
            {
                Zoom = zoom;
                zoomId = id;
                ZoomSettings = settings;
                NextCropAttempt = DateTime.MinValue;
            }

            public bool HasSameShapes(TrackedGroup other)
            {
                if (pictureId != other.pictureId || markerId != other.markerId || zoomId != other.zoomId ||
                    Guides.Count != other.Guides.Count) return false;
                for (int i = 0; i < Guides.Count; i++)
                {
                    if (Guides[i].ShapeId != other.Guides[i].ShapeId) return false;
                }
                return true;
            }
        }

        /// <summary>相对区域和上次原图坐标一并保存，以便文件重开后仍可判断是谁发生变化。</summary>
        private sealed class MarkerAnchor
        {
            public RectangleF Region { get; }
            public float RotationOffset { get; }
            public RectangleF PictureBounds { get; }
            public float PictureRotation { get; }

            private MarkerAnchor(RectangleF region, float rotationOffset, RectangleF pictureBounds, float pictureRotation)
            {
                Region = region;
                RotationOffset = rotationOffset;
                PictureBounds = pictureBounds;
                PictureRotation = pictureRotation;
            }

            public static MarkerAnchor Capture(GeometryState state) => new MarkerAnchor(
                ZoomImageGeometry.GetRelativeRegion(state.PictureBounds, state.PictureRotation, state.MarkerBounds),
                state.MarkerRotation - state.PictureRotation, state.PictureBounds, state.PictureRotation);

            public RectangleF GetMarkerBounds(RectangleF pictureBounds, float pictureRotation) =>
                ZoomImageGeometry.GetRegionBounds(pictureBounds, pictureRotation, Region);

            public string ToMetadata()
            {
                float[] values = { Region.X, Region.Y, Region.Width, Region.Height, RotationOffset,
                    PictureBounds.X, PictureBounds.Y, PictureBounds.Width, PictureBounds.Height, PictureRotation };
                var parts = new string[values.Length + 2];
                parts[0] = "MARKER";
                parts[1] = "2";
                for (int i = 0; i < values.Length; i++)
                    parts[i + 2] = values[i].ToString("R", CultureInfo.InvariantCulture);
                return string.Join(";", parts);
            }

            public static MarkerAnchor Parse(string[] parts)
            {
                if (parts.Length != 12 || parts[1] != "2") return null;
                var values = new float[10];
                for (int i = 0; i < values.Length; i++)
                {
                    if (!float.TryParse(parts[i + 2], NumberStyles.Float, CultureInfo.InvariantCulture, out values[i]) ||
                        float.IsNaN(values[i]) || float.IsInfinity(values[i])) return null;
                }
                if (values[2] <= 0 || values[3] <= 0 || values[7] <= 0 || values[8] <= 0) return null;
                return new MarkerAnchor(new RectangleF(values[0], values[1], values[2], values[3]), values[4],
                    new RectangleF(values[5], values[6], values[7], values[8]), values[9]);
            }
        }

        private sealed class GeometryState
        {
            public RectangleF PictureBounds { get; }
            public RectangleF MarkerBounds { get; }
            public RectangleF ZoomBounds { get; }
            public float PictureRotation { get; }
            public float MarkerRotation { get; }
            public float ZoomRotation { get; }

            public GeometryState(PowerPoint.Shape picture, PowerPoint.Shape marker, PowerPoint.Shape zoom)
            {
                PictureBounds = GetBounds(picture);
                MarkerBounds = GetBounds(marker);
                ZoomBounds = zoom == null ? RectangleF.Empty : GetBounds(zoom);
                PictureRotation = picture.Rotation;
                MarkerRotation = marker.Rotation;
                ZoomRotation = zoom?.Rotation ?? 0;
            }

            private static RectangleF GetBounds(PowerPoint.Shape shape) =>
                new RectangleF(shape.Left, shape.Top, shape.Width, shape.Height);

            public bool EqualsGeometry(GeometryState other) => PictureBounds == other.PictureBounds &&
                MarkerBounds == other.MarkerBounds && ZoomBounds == other.ZoomBounds &&
                PictureRotation == other.PictureRotation && MarkerRotation == other.MarkerRotation &&
                ZoomRotation == other.ZoomRotation;
        }
    }
}
