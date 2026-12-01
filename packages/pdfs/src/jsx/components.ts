import { createPdfJsxNode } from './node';
import type {
  IJsxAbsoluteProps,
  IJsxBarcodeProps,
  IJsxBoxProps,
  IJsxDocumentProps,
  IJsxHeaderFooterProps,
  IJsxImageProps,
  IJsxLineProps,
  IJsxListProps,
  IJsxMultiVariableTextProps,
  IJsxPageBreakProps,
  IJsxPageProps,
  IJsxQrCodeProps,
  IJsxRowProps,
  IJsxShapeProps,
  IJsxSpacerProps,
  IJsxStackProps,
  IJsxStaticProps,
  IJsxSvgProps,
  IJsxTableProps,
  IJsxTextProps,
  IPdfJsxNode,
} from './types';

export function Document(props?: IJsxDocumentProps): IPdfJsxNode<IJsxDocumentProps> {
  return createPdfJsxNode('Document', props);
}

export function Page(props?: IJsxPageProps): IPdfJsxNode<IJsxPageProps> {
  return createPdfJsxNode('Page', props);
}

export function Header(props?: IJsxHeaderFooterProps): IPdfJsxNode<IJsxHeaderFooterProps> {
  return createPdfJsxNode('Header', props);
}

export function Footer(props?: IJsxHeaderFooterProps): IPdfJsxNode<IJsxHeaderFooterProps> {
  return createPdfJsxNode('Footer', props);
}

export function Static(props?: IJsxStaticProps): IPdfJsxNode<IJsxStaticProps> {
  return createPdfJsxNode('Static', props);
}

export function Absolute(props: IJsxAbsoluteProps): IPdfJsxNode<IJsxAbsoluteProps> {
  return createPdfJsxNode('Absolute', props);
}

export function Stack(props?: IJsxStackProps): IPdfJsxNode<IJsxStackProps> {
  return createPdfJsxNode('Stack', props);
}

export function Row(props?: IJsxRowProps): IPdfJsxNode<IJsxRowProps> {
  return createPdfJsxNode('Row', props);
}

export function Box(props?: IJsxBoxProps): IPdfJsxNode<IJsxBoxProps> {
  return createPdfJsxNode('Box', props);
}

export function Spacer(props?: IJsxSpacerProps): IPdfJsxNode<IJsxSpacerProps> {
  return createPdfJsxNode('Spacer', props);
}

export function PageBreak(props?: IJsxPageBreakProps): IPdfJsxNode<IJsxPageBreakProps> {
  return createPdfJsxNode('PageBreak', props);
}

export function Text(props?: IJsxTextProps): IPdfJsxNode<IJsxTextProps> {
  return createPdfJsxNode('Text', props);
}

export function MultiVariableText(
  props?: IJsxMultiVariableTextProps
): IPdfJsxNode<IJsxMultiVariableTextProps> {
  return createPdfJsxNode('MultiVariableText', props);
}

export function Image(props?: IJsxImageProps): IPdfJsxNode<IJsxImageProps> {
  return createPdfJsxNode('Image', props);
}

export function Svg(props?: IJsxSvgProps): IPdfJsxNode<IJsxSvgProps> {
  return createPdfJsxNode('Svg', props);
}

export function Rectangle(props?: IJsxShapeProps): IPdfJsxNode<IJsxShapeProps> {
  return createPdfJsxNode('Rectangle', props);
}

export function Ellipse(props?: IJsxShapeProps): IPdfJsxNode<IJsxShapeProps> {
  return createPdfJsxNode('Ellipse', props);
}

export function Line(props?: IJsxLineProps): IPdfJsxNode<IJsxLineProps> {
  return createPdfJsxNode('Line', props);
}

export function List(props?: IJsxListProps): IPdfJsxNode<IJsxListProps> {
  return createPdfJsxNode('List', props);
}

export function Table(props?: IJsxTableProps): IPdfJsxNode<IJsxTableProps> {
  return createPdfJsxNode('Table', props);
}

export function Barcode(props?: IJsxBarcodeProps): IPdfJsxNode<IJsxBarcodeProps> {
  return createPdfJsxNode('Barcode', props);
}

export function QrCode(props?: IJsxQrCodeProps): IPdfJsxNode<IJsxQrCodeProps> {
  return createPdfJsxNode('QrCode', props);
}
