//! Slide transitions, read from and written to `p:transition`.

use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use crate::slide_splice::collect_used;
use crate::xml::{XmlElement, XmlNode};

const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const P14_NS: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";

/// How one slide replaces the previous one in a slide show.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SlideTransition {
    pub effect: TransitionEffect,
    /// PowerPoint reads an absent speed as fast.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub speed: Option<TransitionSpeed>,
    /// The exact length, which PowerPoint 2010 and later prefer over `speed`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub duration_ms: Option<u32>,
    #[serde(default = "advances")]
    pub advance_on_click: bool,
    /// Moves on by itself after this time on the slide.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance_after_ms: Option<u32>,
}

fn advances() -> bool {
    true
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum TransitionEffect {
    /// No effect, only the advance settings.
    None,
    Cut {
        #[serde(default)]
        through_black: bool,
    },
    Fade {
        #[serde(default)]
        through_black: bool,
    },
    Push {
        #[serde(default)]
        direction: TransitionDirection,
    },
    Wipe {
        #[serde(default)]
        direction: TransitionDirection,
    },
    Split {
        #[serde(default)]
        orientation: TransitionOrientation,
        #[serde(default)]
        motion: TransitionMotion,
    },
    /// An effect the file has that is not modeled; it can be kept or replaced, not written.
    Other { name: String },
}

/// The way the effect moves.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TransitionDirection {
    #[default]
    Left,
    Up,
    Right,
    Down,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TransitionOrientation {
    #[default]
    Horizontal,
    Vertical,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TransitionMotion {
    In,
    #[default]
    Out,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TransitionSpeed {
    Slow,
    Medium,
    Fast,
}

/// The transition `mc:AlternateContent` holds, from the choice newer versions show.
fn declared(element: &XmlElement) -> Option<&XmlElement> {
    match element.local_name() {
        "transition" => Some(element),
        "AlternateContent" => ["Choice", "Fallback"].into_iter().find_map(|branch| {
            element
                .children_named(branch)
                .find_map(|branch| branch.child("transition"))
        }),
        _ => None,
    }
}

fn effect(element: &XmlElement) -> TransitionEffect {
    let Some(effect) = element
        .child_elements()
        .find(|child| !matches!(child.local_name(), "sndAc" | "extLst"))
    else {
        return TransitionEffect::None;
    };
    let through_black = matches!(effect.attribute("thruBlk"), Some("1" | "true" | "on"));
    let direction = match effect.attribute("dir") {
        Some("u") => TransitionDirection::Up,
        Some("r") => TransitionDirection::Right,
        Some("d") => TransitionDirection::Down,
        _ => TransitionDirection::Left,
    };
    match effect.local_name() {
        "cut" => TransitionEffect::Cut { through_black },
        "fade" => TransitionEffect::Fade { through_black },
        "push" => TransitionEffect::Push { direction },
        "wipe" => TransitionEffect::Wipe { direction },
        "split" => TransitionEffect::Split {
            orientation: match effect.attribute("orient") {
                Some("vert") => TransitionOrientation::Vertical,
                _ => TransitionOrientation::Horizontal,
            },
            motion: match effect.attribute("dir") {
                Some("in") => TransitionMotion::In,
                _ => TransitionMotion::Out,
            },
        },
        name => TransitionEffect::Other {
            name: name.to_owned(),
        },
    }
}

pub(crate) fn parse_transition(root: &XmlElement) -> Option<SlideTransition> {
    let element = root.child_elements().find_map(declared)?;
    Some(SlideTransition {
        effect: effect(element),
        speed: match element.attribute("spd") {
            Some("slow") => Some(TransitionSpeed::Slow),
            Some("med") => Some(TransitionSpeed::Medium),
            Some("fast") => Some(TransitionSpeed::Fast),
            _ => None,
        },
        duration_ms: element
            .attribute_local("dur")
            .and_then(|value| value.parse().ok()),
        advance_on_click: !matches!(element.attribute("advClick"), Some("0" | "false" | "off")),
        advance_after_ms: element
            .attribute("advTm")
            .and_then(|value| value.parse().ok()),
    })
}

fn effect_element(effect: &TransitionEffect, name: impl Fn(&str) -> String) -> Option<XmlElement> {
    let black = |local: &str, through_black: bool| {
        let element = XmlElement::new(name(local));
        if through_black {
            element.with_attribute("thruBlk", "1")
        } else {
            element
        }
    };
    let directed = |local: &str, direction: TransitionDirection| {
        let element = XmlElement::new(name(local));
        match direction {
            TransitionDirection::Left => element,
            TransitionDirection::Up => element.with_attribute("dir", "u"),
            TransitionDirection::Right => element.with_attribute("dir", "r"),
            TransitionDirection::Down => element.with_attribute("dir", "d"),
        }
    };
    Some(match effect {
        TransitionEffect::None | TransitionEffect::Other { .. } => return None,
        TransitionEffect::Cut { through_black } => black("cut", *through_black),
        TransitionEffect::Fade { through_black } => black("fade", *through_black),
        TransitionEffect::Push { direction } => directed("push", *direction),
        TransitionEffect::Wipe { direction } => directed("wipe", *direction),
        TransitionEffect::Split {
            orientation,
            motion,
        } => {
            let mut element = XmlElement::new(name("split"));
            if *orientation == TransitionOrientation::Vertical {
                element.set_attribute("orient", "vert");
            }
            if *motion == TransitionMotion::In {
                element.set_attribute("dir", "in");
            }
            element
        }
    })
}

/// Replaces or removes the slide's transition; a sound it plays stays with a replacement.
pub(crate) fn write_transition(root: &mut XmlElement, transition: Option<&SlideTransition>) {
    let is_transition =
        |child: &XmlNode| matches!(child, XmlNode::Element(element) if declared(element).is_some());
    let existing = root.children.iter().position(is_transition);
    let Some(transition) = transition else {
        root.children.retain(|child| !is_transition(child));
        return;
    };
    let prefix = root.name.rsplit_once(':').map(|(prefix, _)| prefix);
    let name = |local: &str| match prefix {
        Some(prefix) => format!("{prefix}:{local}"),
        None => local.to_owned(),
    };
    let sound = root
        .child_elements()
        .find_map(declared)
        .and_then(|element| element.child("sndAc"))
        .filter(|sound| {
            let mut used = HashSet::new();
            collect_used(sound, &mut used);
            used.iter()
                .all(|prefix| root.attribute(&format!("xmlns:{prefix}")).is_some())
        });
    let mut element = XmlElement::new(name("transition"));
    if let Some(speed) = transition.speed {
        element.set_attribute(
            "spd",
            match speed {
                TransitionSpeed::Slow => "slow",
                TransitionSpeed::Medium => "med",
                TransitionSpeed::Fast => "fast",
            },
        );
    }
    if !transition.advance_on_click {
        element.set_attribute("advClick", "0");
    }
    if let Some(after) = transition.advance_after_ms {
        element.set_attribute("advTm", after.to_string());
    }
    for child in effect_element(&transition.effect, name)
        .into_iter()
        .chain(sound.cloned())
    {
        element = element.with_child(child);
    }
    if let Some(duration) = transition.duration_ms {
        let timed = element
            .clone()
            .with_attribute("p14:dur", duration.to_string());
        element = XmlElement::new("mc:AlternateContent")
            .with_attribute("xmlns:mc", MC_NS)
            .with_child(
                XmlElement::new("mc:Choice")
                    .with_attribute("xmlns:p14", P14_NS)
                    .with_attribute("Requires", "p14")
                    .with_child(timed),
            )
            .with_child(XmlElement::new("mc:Fallback").with_child(element));
    }
    let position = existing.unwrap_or_else(|| {
        root.children
            .iter()
            .rposition(|child| {
                matches!(child, XmlNode::Element(element)
                    if matches!(element.local_name(), "cSld" | "clrMapOvr"))
            })
            .map_or(0, |index| index + 1)
    });
    let element = XmlNode::Element(element);
    if existing.is_some() {
        root.children[position] = element;
    } else {
        root.children.insert(position, element);
    }
}
