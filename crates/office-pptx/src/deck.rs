//! An open `.pptx` package: its slides, layouts and notes.

use crate::markup::{self, A, NAMESPACES, P, R, Size};
use office_core::error::{OfficeCoreError, Result};
use office_core::package::Package;
use office_core::xml::{self, Element, Tree};
use std::collections::{HashMap, HashSet};
use std::path::Path;

const TYPE: &str = "application/vnd.openxmlformats-officedocument";
/// Slide ids run from 256 up to, but not including, the master id range.
const FIRST_SLIDE_ID: u32 = 256;
const SLIDE_ID_LIMIT: u32 = 2_147_483_648;
/// Large corporate templates have a hundred or so layouts per master.
const MAX_LAYOUTS: usize = 1_000;
/// Slides and notes pages one edit will look through.
const MAX_PAGES: usize = 20_000;

pub struct Deck {
    pub package: Package,
    /// The presentation part, normally `ppt/presentation.xml`.
    part: String,
}

fn invalid(message: impl Into<String>) -> OfficeCoreError {
    OfficeCoreError::Invalid(message.into())
}

/// A layout's `type`, and its text placeholders as ready-made `<p:ph>`s.
struct Layout {
    part: String,
    kind: String,
    title: Option<String>,
    body: Option<String>,
}

impl Deck {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        let mut package = Package::open(path)?;
        let part = package.main_part()?;
        let source = package.text(&part)?;
        if !Tree::parse(&source)?.root().is(P, "presentation") {
            return Err(invalid(
                "not a regular PowerPoint file (Strict Open XML files can't be edited; save it \
                 as a regular .pptx first)",
            ));
        }
        Ok(Self { package, part })
    }

    /// The relationship id of each slide, in presentation order.
    fn slide_links(&mut self) -> Result<Vec<String>> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let list = tree.root().child(P, "sldIdLst");
        let slides = list.into_iter().flat_map(|l| l.children()).filter(|e| e.is(P, "sldId"));
        Ok(slides.map(|e| e.attr_ns(R, "id").unwrap_or_default()).collect())
    }

    fn slide_part(&mut self, link: &str) -> Result<String> {
        let relationships = self.package.relationships(&self.part)?;
        let found = relationships.into_iter().find(|r| r.id == link);
        found
            .map(|r| r.target)
            .ok_or_else(|| invalid(format!("the slide list has a broken link ({link})")))
    }

    /// Every slide part and its notes, in deck order.
    pub fn slides_and_notes(&mut self) -> Result<Vec<String>> {
        let relationships = self.package.relationships(&self.part)?;
        let targets: HashMap<String, String> =
            relationships.into_iter().map(|r| (r.id, r.target)).collect();
        let (mut parts, mut seen) = (Vec::new(), HashSet::new());
        for link in self.slide_links()? {
            let slide = targets
                .get(&link)
                .ok_or_else(|| invalid(format!("the slide list has a broken link ({link})")))?;
            if seen.insert(slide.clone()) {
                parts.push(slide.clone());
                let notes = self.package.related(slide, "notesSlide")?;
                parts.extend(notes.filter(|notes| seen.insert(notes.clone())));
            }
            if parts.len() > MAX_PAGES {
                return Err(invalid("the deck has too many slides to edit safely"));
            }
        }
        Ok(parts)
    }

    pub fn slide(&mut self, index: usize) -> Result<String> {
        let links = self.slide_links()?;
        let link = links.get(index).ok_or_else(|| {
            invalid(format!("slide index {index} is out of range ({} slides, from 0)", links.len()))
        })?;
        self.slide_part(link)
    }

    fn size(&mut self, element: &str, default: Size) -> Result<Size> {
        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let size = tree.root().child(P, element).and_then(|e| {
            Some((e.attr("cx")?.parse().ok()?, e.attr("cy")?.parse().ok()?))
        });
        Ok(size.filter(|&(cx, cy)| cx > 0 && cy > 0).unwrap_or(default))
    }

    pub fn slide_size(&mut self) -> Result<Size> {
        self.size("sldSz", (12_192_000, 6_858_000))
    }

    /// The layouts available next to the last slide, or in the first slide
    /// master if there are no slides.
    fn layouts(&mut self) -> Result<Vec<Layout>> {
        let mut master = None;
        if let Some(link) = self.slide_links()?.last() {
            let last = self.slide_part(link)?;
            if let Some(layout) = self.package.related(&last, "slideLayout")? {
                master = self.package.related(&layout, "slideMaster")?;
            }
        }
        if master.is_none() {
            master = self.package.related(&self.part, "slideMaster")?;
        }
        let master = master.ok_or_else(|| invalid("the presentation has no slide master"))?;

        // The master lists its layouts in the order PowerPoint shows them.
        let links: HashMap<String, String> =
            self.package.relationships(&master)?.into_iter().map(|r| (r.id, r.target)).collect();
        let source = self.package.text(&master)?;
        let tree = Tree::parse(&source)?;
        let list = tree.root().child(P, "sldLayoutIdLst");
        let ids = list.into_iter().flat_map(|l| l.children()).filter_map(|e| e.attr_ns(R, "id"));
        let mut seen = HashSet::new();
        let parts = ids.filter_map(|id| links.get(&id)).filter(|part| seen.insert(*part));
        parts.take(MAX_LAYOUTS).map(|part| self.layout(part.clone())).collect()
    }

    fn layout(&mut self, part: String) -> Result<Layout> {
        let source = self.package.text(&part)?;
        let tree = Tree::parse(&source)?;
        let (mut title, mut body) = (None, None);
        for ph in tree.root().descendants().filter(|e| e.is(P, "ph")) {
            let kind = ph.attr("type");
            let slot = match kind.as_deref() {
                Some("title" | "ctrTitle") => &mut title,
                None | Some("obj" | "body") => &mut body,
                _ => continue,
            };
            if slot.is_none() {
                let attributes = ["type", "orient", "sz", "idx"].iter().filter_map(|&name| {
                    // The schema's values are all short words or numbers.
                    let value = ph.attr(name).filter(|value| value.len() <= 32)?;
                    Some(format!(" {name}=\"{}\"", xml::escape(&value)))
                });
                *slot = Some(format!("<p:ph{}/>", attributes.collect::<String>()));
            }
        }
        let kind = tree.root().attr("type").unwrap_or_default();
        Ok(Layout { part, kind, title, body })
    }

    /// Appends a slide with an optional title and bullets, in the deck's
    /// own style. Returns the new slide's part name.
    pub fn add_text_slide(&mut self, title: Option<&str>, bullets: &[String]) -> Result<String> {
        let layouts = self.layouts()?;
        let wanted = match (title.is_some(), bullets.is_empty()) {
            (_, false) => "obj",
            (true, true) => "titleOnly",
            (false, true) => "blank",
        };
        let fits = |l: &&Layout| {
            (title.is_none() || l.title.is_some()) && (bullets.is_empty() || l.body.is_some())
        };
        let layout = layouts
            .iter()
            .find(|l| l.kind == wanted && fits(l))
            .or_else(|| layouts.iter().find(fits))
            .or_else(|| layouts.first())
            .ok_or_else(|| invalid("the slide master has no layouts"))?;

        let (width, height) = self.slide_size()?;
        let margin = width / 12;
        let mut shapes = String::new();
        if let Some(title) = title {
            // A title is one paragraph, whatever line breaks it contains.
            let text = markup::paragraphs(&title.split_whitespace().collect::<Vec<_>>().join(" "));
            shapes += &match &layout.title {
                Some(ph) => markup::placeholder(2, "Title 1", ph, &text),
                None => markup::text_box(
                    2,
                    (margin, height / 16),
                    (width - 2 * margin, height / 6),
                    &text,
                ),
            };
        }
        if !bullets.is_empty() {
            let text: String = bullets.iter().map(|b| markup::paragraphs(b)).collect();
            shapes += &match &layout.body {
                Some(ph) => markup::placeholder(3, "Content Placeholder 2", ph, &text),
                None => markup::text_box(
                    3,
                    (margin, height / 4),
                    (width - 2 * margin, height * 5 / 8),
                    &text,
                ),
            };
        }
        self.add_slide(&layout.part, &shapes)
    }

    /// Appends a slide holding only `shapes`.
    pub fn add_blank_slide(&mut self, shapes: &str) -> Result<String> {
        let layouts = self.layouts()?;
        // Unfilled layout placeholders don't show, so any layout will do.
        let layout = layouts
            .iter()
            .find(|l| l.kind == "blank")
            .or_else(|| layouts.first())
            .ok_or_else(|| invalid("the slide master has no layouts"))?;
        self.add_slide(&layout.part, shapes)
    }

    fn add_slide(&mut self, layout: &str, shapes: &str) -> Result<String> {
        let part = self.package.unused_name("ppt/slides/slide", ".xml");
        let content_type = format!("{TYPE}.presentationml.slide+xml");
        self.package.add(&part, &content_type, markup::slide(shapes))?;
        self.package.relate(&part, "slideLayout", layout)?;
        let relationship = self.package.relate(&self.part, "slide", &part)?;

        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let root = tree.root();
        let list = root.child(P, "sldIdLst");
        let used: HashSet<u32> = list
            .into_iter()
            .flat_map(|l| l.children())
            .filter_map(|e| e.attr("id")?.parse().ok())
            .collect();
        let next = used.iter().max().map_or(FIRST_SLIDE_ID, |max| max.saturating_add(1));
        let id = if (FIRST_SLIDE_ID..SLIDE_ID_LIMIT).contains(&next) {
            next
        } else {
            (FIRST_SLIDE_ID..SLIDE_ID_LIMIT).find(|id| !used.contains(id)).unwrap()
        };

        let declarations = root.declarations(NAMESPACES);
        let entry = format!(r#"<p:sldId{declarations} id="{id}" r:id="{relationship}"/>"#);
        let mut edits = vec![match list {
            Some(list) => list.append(entry),
            None => after_masters(root, &["sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst"])?
                .insert_after(format!("<p:sldIdLst{declarations}>{entry}</p:sldIdLst>")),
        }];
        // A deck divided into sections lists every slide a second time.
        let section = root.descendants().filter(|e| e.local_name() == "section").last();
        let list = section.and_then(|s| s.children().find(|e| e.local_name() == "sldIdLst"));
        if let Some(list) = list {
            let declaration = list.declarations(&[("p14", list.namespace())]);
            edits.push(list.append(format!(r#"<p14:sldId{declaration} id="{id}"/>"#)));
        }
        let edited = xml::apply(&source, edits)?;
        self.package.set(&self.part, edited);
        Ok(part)
    }

    /// Adds a shape on top of everything else on a slide.
    pub fn add_shape(&mut self, slide: &str, shape: impl FnOnce(u32) -> String) -> Result<()> {
        let source = self.package.text(slide)?;
        let tree = Tree::parse(&source)?;
        let shapes = tree
            .root()
            .child(P, "cSld")
            .and_then(|e| e.child(P, "spTree"))
            .ok_or_else(|| invalid(format!("{slide} has no shape tree")))?;
        let markup = shape(next_shape_id(shapes));
        let edit = match shapes.child(P, "extLst") {
            Some(extensions) => extensions.insert_before(markup),
            None => shapes.append(markup),
        };
        let edited = xml::apply(&source, vec![edit])?;
        self.package.set(slide, edited);
        Ok(())
    }

    /// Replaces the text of a slide's notes, creating them if needed.
    pub fn set_notes(&mut self, slide: &str, text: &str) -> Result<()> {
        if let Some(notes) = self.package.related(slide, "notesSlide")? {
            return self.replace_notes(&notes, text);
        }
        let master = self.notes_master()?;
        let part = self.package.unused_name("ppt/notesSlides/notesSlide", ".xml");
        let content_type = format!("{TYPE}.presentationml.notesSlide+xml");
        self.package.add(&part, &content_type, markup::notes_slide(text))?;
        self.package.relate(&part, "notesMaster", &master)?;
        self.package.relate(&part, "slide", slide)?;
        self.package.relate(slide, "notesSlide", &part)?;
        Ok(())
    }

    fn replace_notes(&mut self, notes: &str, text: &str) -> Result<()> {
        let source = self.package.text(notes)?;
        let tree = Tree::parse(&source)?;
        let is_body = |e: &Element| {
            e.descendants().any(|ph| ph.is(P, "ph") && ph.attr("type").as_deref() == Some("body"))
        };
        let body = tree
            .root()
            .descendants()
            .filter(|e| e.is(P, "sp"))
            .find(is_body)
            .and_then(|shape| shape.child(P, "txBody"));
        let Some(body) = body else {
            let paragraphs = markup::paragraphs(text);
            return self.add_shape(notes, |id| {
                markup::placeholder(id, "Notes Placeholder", markup::NOTES_BODY_PH, &paragraphs)
            });
        };
        let declarations = body.declarations(&[("a", A)]);
        let paragraphs =
            markup::paragraphs(text).replace("<a:p>", &format!("<a:p{declarations}>")).replace(
                "<a:p/>",
                &format!("<a:p{declarations}/>"),
            );
        let old = body.children().filter(|e| e.is(A, "p"));
        let mut edits: Vec<xml::Edit> = old.map(|p| p.replace("")).collect();
        edits.push(body.append(paragraphs));
        let edited = xml::apply(&source, edits)?;
        self.package.set(notes, edited);
        Ok(())
    }

    /// The deck's notes master, added if it has none.
    fn notes_master(&mut self) -> Result<String> {
        if let Some(master) = self.package.related(&self.part, "notesMaster")? {
            return Ok(master);
        }
        // PowerPoint repairs decks whose notes master shares a theme part,
        // so it gets its own copy of the slide master's.
        let slide_master = self
            .package
            .related(&self.part, "slideMaster")?
            .ok_or_else(|| invalid("the presentation has no slide master"))?;
        let source_theme = self
            .package
            .related(&slide_master, "theme")?
            .ok_or_else(|| invalid("the slide master has no theme"))?;
        let theme_data = self.package.part(&source_theme)?;
        let theme_links = self.package.relationships(&source_theme)?;
        let theme = self.package.unused_name("ppt/theme/theme", ".xml");
        self.package.add(&theme, &format!("{TYPE}.theme+xml"), theme_data)?;
        if !theme_links.is_empty() {
            // Themes can hold pictures; the copy sits in the same folder, so
            // the same links work.
            let rels = |part: &str| {
                let file = part.rsplit('/').next().unwrap_or(part);
                format!("{}_rels/{file}.rels", &part[..part.len() - file.len()])
            };
            let links = self.package.part(&rels(&source_theme))?;
            self.package.set(&rels(&theme), links);
        }

        let notes_size = self.size("notesSz", (6_858_000, 9_144_000))?;
        let slide_size = self.slide_size()?;
        let part = self.package.unused_name("ppt/notesMasters/notesMaster", ".xml");
        let content_type = format!("{TYPE}.presentationml.notesMaster+xml");
        self.package.add(&part, &content_type, markup::notes_master(notes_size, slide_size))?;
        self.package.relate(&part, "theme", &theme)?;
        let relationship = self.package.relate(&self.part, "notesMaster", &part)?;

        let source = self.package.text(&self.part)?;
        let tree = Tree::parse(&source)?;
        let declarations = tree.root().declarations(NAMESPACES);
        let edit = after_masters(tree.root(), &["sldMasterIdLst"])?.insert_after(format!(
            r#"<p:notesMasterIdLst{declarations}><p:notesMasterId r:id="{relationship}"/></p:notesMasterIdLst>"#
        ));
        let edited = xml::apply(&source, vec![edit])?;
        self.package.set(&self.part, edited);
        Ok(part)
    }
}

/// The last of the presentation's children named in `names`.
fn after_masters<'t>(root: Element<'t>, names: &[&str]) -> Result<Element<'t>> {
    let lists = root.children().filter(|e| names.iter().any(|name| e.is(P, name)));
    lists.last().ok_or_else(|| invalid("the presentation has no slide master list"))
}

fn next_shape_id(shapes: Element) -> u32 {
    let ids = shapes.descendants().filter(|e| e.is(P, "cNvPr"));
    let highest = ids.filter_map(|e| e.attr("id")?.parse::<u32>().ok()).max();
    highest.unwrap_or(1).saturating_add(1)
}
