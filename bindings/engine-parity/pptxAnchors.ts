import * as byText from '../pptx-native/js/anchors';
import * as byValue from '../../packages/pptx/src/wasm/anchors';

/** The anchor functions in the form the engine of `doc` has. */
export const anchors = (doc: object): typeof byValue => ('anchorUnits' in doc ? byValue : byText);
