use crate::errors::Result;
use crate::fsshttpb::data::exguid::ExGuid;
use crate::one::property::author::Author;
use crate::one::property::color::Color;
use crate::one::property::color_ref::ColorRef;
use crate::one::property::object_reference::ObjectReference;
use crate::one::property::page_size::PageSize;
use crate::one::property::time::Time;
use crate::one::property::{PropertyType, simple};
use crate::one::property_set::{PropertySetId, assert_property_set};
use crate::onenote::ParserContext;
use crate::onestore::Object;

/// A page.
///
/// See [\[MS-ONE\] 2.2.19].
///
/// [\[MS-ONE\] 2.2.19]: https://docs.microsoft.com/en-us/openspecs/office_file_formats/ms-one/e381b7c7-b434-43a2-ba23-0d08bafd281a
#[derive(Debug)]
#[allow(dead_code)]
pub(crate) struct Data {
    pub(crate) last_modified: Option<Time>,
    pub(crate) cached_title: Option<String>,
    pub(crate) author: Option<Author>,
    pub(crate) content: Vec<ExGuid>,
    pub(crate) title: Option<ExGuid>,
    pub(crate) recognized_text: Option<ExGuid>,
    pub(crate) orientation_portrait: bool,
    pub(crate) page_width: Option<f32>,
    pub(crate) page_height: Option<f32>,
    pub(crate) page_margin_origin_x: Option<f32>,
    pub(crate) page_margin_origin_y: Option<f32>,
    pub(crate) page_margin_left: Option<f32>,
    pub(crate) page_margin_right: Option<f32>,
    pub(crate) page_margin_top: Option<f32>,
    pub(crate) page_margin_bottom: Option<f32>,
    pub(crate) page_size: PageSize,
    pub(crate) rtl: bool,
    pub(crate) background_color: Option<ColorRef>,
    pub(crate) rule_lines_horizontal: Option<RuleLinesData>,
    pub(crate) rule_lines_vertical: Option<RuleLinesData>,
}

/// One direction of a page's rule lines (undocumented properties).
#[derive(Debug)]
pub(crate) struct RuleLinesData {
    pub(crate) kind: u32,
    pub(crate) spacing: Option<f32>,
    pub(crate) color: Option<Color>,
}

impl RuleLinesData {
    fn parse(
        direction: &str,
        [kind, spacing, color]: [PropertyType; 3],
        object: &Object,
        ctx: &mut ParserContext,
    ) -> Option<RuleLinesData> {
        let kind = lenient(
            simple::parse_u32(kind, object),
            "rule line kind",
            object,
            ctx,
        );
        let spacing = lenient(
            simple::parse_f32(spacing, object),
            "rule line spacing",
            object,
            ctx,
        );
        let color = lenient(
            Color::parse_argb(color, object),
            "rule line color",
            object,
            ctx,
        );

        let Some(kind) = kind else {
            if spacing.is_some() || color.is_some() {
                warn!(
                    ctx,
                    "page node {:?} has a {direction} rule line spacing or color but no kind, ignoring them",
                    object.id()
                );
            }
            return None;
        };

        Some(RuleLinesData {
            kind,
            spacing,
            color,
        })
    }
}

/// The page background properties are undocumented and only cosmetic, so a
/// value that does not parse is reported and treated as missing instead of
/// failing the page.
fn lenient<T>(
    value: Result<Option<T>>,
    what: &str,
    object: &Object,
    ctx: &mut ParserContext,
) -> Option<T> {
    value.unwrap_or_else(|err| {
        warn!(
            ctx,
            "ignoring the invalid {what} of page node {:?}: {err}",
            object.id()
        );
        None
    })
}

pub(crate) fn parse(object: &Object, ctx: &mut ParserContext) -> Result<Data> {
    assert_property_set(object, PropertySetId::PageNode)?;

    let last_modified = Time::parse(PropertyType::LastModifiedTime, object)?;
    let cached_title = simple::parse_string(PropertyType::CachedTitleStringFromPage, object)?;
    let author = Author::parse(object)?;
    let content =
        ObjectReference::parse_vec(PropertyType::ElementChildNodes, object)?.unwrap_or_default();
    let title = ObjectReference::parse_vec(PropertyType::StructureElementChildNodes, object)?
        .unwrap_or_default()
        .first()
        .copied();
    let recognized_text =
        ObjectReference::parse(PropertyType::PageRecognizedTextContainer, object)?;
    let orientation_portrait =
        simple::parse_bool(PropertyType::PortraitPage, object)?.unwrap_or_default();
    let page_width = simple::parse_f32(PropertyType::PageWidth, object)?;
    let page_height = simple::parse_f32(PropertyType::PageHeight, object)?;
    let page_margin_origin_x = simple::parse_f32(PropertyType::PageMarginOriginX, object)?;
    let page_margin_origin_y = simple::parse_f32(PropertyType::PageMarginOriginY, object)?;
    let page_margin_left = simple::parse_f32(PropertyType::PageMarginLeft, object)?;
    let page_margin_right = simple::parse_f32(PropertyType::PageMarginRight, object)?;
    let page_margin_top = simple::parse_f32(PropertyType::PageMarginTop, object)?;
    let page_margin_bottom = simple::parse_f32(PropertyType::PageMarginBottom, object)?;
    let page_size = PageSize::parse(PropertyType::PageSize, object)?.unwrap_or_default();
    let rtl = simple::parse_bool(PropertyType::EditRootRtl, object)?.unwrap_or_default();
    let background_color = lenient(
        ColorRef::parse(PropertyType::PageBackgroundColor, object),
        "page color",
        object,
        ctx,
    );
    let rule_lines_horizontal = RuleLinesData::parse(
        "horizontal",
        [
            PropertyType::RuleLinesHorizontalKind,
            PropertyType::RuleLinesHorizontalSpacing,
            PropertyType::RuleLinesHorizontalColor,
        ],
        object,
        ctx,
    );
    let rule_lines_vertical = RuleLinesData::parse(
        "vertical",
        [
            PropertyType::RuleLinesVerticalKind,
            PropertyType::RuleLinesVerticalSpacing,
            PropertyType::RuleLinesVerticalColor,
        ],
        object,
        ctx,
    );

    let data = Data {
        last_modified,
        cached_title,
        author,
        content,
        title,
        recognized_text,
        orientation_portrait,
        page_width,
        page_height,
        page_margin_origin_x,
        page_margin_origin_y,
        page_margin_left,
        page_margin_right,
        page_margin_top,
        page_margin_bottom,
        page_size,
        rtl,
        background_color,
        rule_lines_horizontal,
        rule_lines_vertical,
    };

    Ok(data)
}
