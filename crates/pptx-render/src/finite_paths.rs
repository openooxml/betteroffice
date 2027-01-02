//! Paths a message can hold: it has no number that is not finite, and JSON text showed null there,
//! which a canvas takes for 0.

use ooxml_drawingml::GeometryPathCommand;

use crate::{Primitive, Shadow, SurfaceDisplayList};

impl SurfaceDisplayList {
    /// The list with 0 for every number of a path that is not finite.
    #[doc(hidden)]
    pub fn with_finite_paths(&self) -> Self {
        let mut list = self.clone();
        list.primitives.iter_mut().for_each(primitive);
        list
    }
}

fn primitive(one: &mut Primitive) {
    match one {
        Primitive::Shape {
            path, clip, shadow, ..
        } => {
            commands(path);
            clip.iter_mut().for_each(commands);
            shadow.iter_mut().for_each(shadow_paths);
        }
        Primitive::Image { path, shadow, .. } => {
            path.iter_mut().for_each(commands);
            shadow.iter_mut().for_each(shadow_paths);
        }
        Primitive::TextBox { text_shadow, .. } => text_shadow.iter_mut().for_each(shadow_paths),
        Primitive::Chart { primitives, .. } | Primitive::Table { primitives, .. } => {
            primitives.iter_mut().for_each(primitive);
        }
        Primitive::Placeholder { .. } => {}
    }
}

fn shadow_paths(shadow: &mut Shadow) {
    shadow
        .paths
        .iter_mut()
        .for_each(|one| commands(&mut one.path));
}

fn commands(path: &mut Vec<GeometryPathCommand>) {
    let finite = |number: &mut f64| {
        if !number.is_finite() {
            *number = 0.0;
        }
    };
    for command in path {
        match command {
            GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => {
                [x, y].into_iter().for_each(finite);
            }
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                [cpx, cpy, x, y].into_iter().for_each(finite);
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                [cp1x, cp1y, cp2x, cp2y, x, y].into_iter().for_each(finite);
            }
            GeometryPathCommand::Close => {}
        }
    }
}
