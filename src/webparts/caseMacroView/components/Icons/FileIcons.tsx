import * as React from 'react';
import docsetUrl from '../../assets/icons/docset.svg';

/**
 * Modern, color-locked SVGs that do NOT inherit theme color.
 * We avoid Fluent UI <Icon> here so nothing picks up `color: themePrimary`.
 */

const BaseFileSVG: React.FC<{ label: string; fill: string; textColor?: string }> = ({ label, fill, textColor }) => (
  <svg
    width="20"
    height="20"
    viewBox="0 0 20 20"
    aria-hidden
    focusable="false"
    style={{ display: 'inline-block' }}
  >
    {/* Paper */}
    <path d="M4 1.5h7.2l4 4V18a1 1 0 0 1-1 1H4.9a.9.9 0 0 1-.9-.9V2.4c0-.5.4-.9.9-.9z" fill={fill}/>
    {/* Dog-ear */}
    <path d="M11.2 1.5V5c0 .55.45 1 1 1h3.4l-4.4-4.5z" fill="#fff" fillOpacity="0.9"/>
    {/* Label pill */}
    <rect x="4.8" y="12.4" rx="2" ry="2" width="10.4" height="4" fill="#ffffff" fillOpacity="0.9"/>
    <text
      x="10" y="15"
      textAnchor="middle"
      fontFamily="Segoe UI, Arial, sans-serif"
      fontWeight="700"
      fontSize="8"
      fill={textColor ?? '#333'}
    >
      {label}
    </text>
  </svg>
);

const DocxIcon = () => <BaseFileSVG label="DOCX" fill="#2B579A" textColor="#17325f" />;
const XlsxIcon = () => <BaseFileSVG label="XLSX" fill="#217346" textColor="#0f3d25" />;
const PptxIcon = () => <BaseFileSVG label="PPTX" fill="#D24726" textColor="#7b2b15" />;
const PdfIcon  = () => <BaseFileSVG label="PDF"  fill="#C81E1E" textColor="#6e0f0f" />;
const ImgIcon  = () => <BaseFileSVG label="IMG"  fill="#8A2BE2" textColor="#3e1370" />;
const TxtIcon  = () => <BaseFileSVG label="TXT"  fill="#7A7A7A" textColor="#2e2e2e" />;
const FileIcon = () => <BaseFileSVG label="FILE" fill="#6D6D6D" textColor="#2b2b2b" />;

/** Windows-style folder (own fill/stroke so it never inherits theme color) */
export const FolderIcon: React.FC = () => (
  <svg width="20" height="20" viewBox="0 0 24 24" aria-hidden focusable="false" style={{ display: 'inline-block' }}>
    <path d="M3 6.5h6l1.6 1.8H21a1 1 0 0 1 1 1v8.7a1 1 0 0 1-1 1H3.9a.9.9 0 0 1-.9-.9V7.4c0-.5.4-.9.9-.9z"
          fill="#F6C65B" stroke="#B5812B"/>
    <path d="M3 9.8h18.9" stroke="#B5812B" opacity="0.5"/>
  </svg>
);

/** Document Set → render your SVG as-is (no mask, no tint) so it keeps original colors */
export const DocSetIcon: React.FC = () => (
  <img src={docsetUrl} width={20} height={20} alt="" style={{ display: 'inline-block' }} />
);

/** File glyph by extension (also color-locked) */
export const FileGlyph: React.FC<{ name: string }> = ({ name }) => {
  const ext = (name.split('.').pop() || '').toLowerCase();

  if (['doc','docx'].includes(ext)) return <DocxIcon/>;
  if (['xls','xlsx','csv'].includes(ext)) return <XlsxIcon/>;
  if (['ppt','pptx'].includes(ext)) return <PptxIcon/>;
  if (['pdf'].includes(ext))         return <PdfIcon/>;
  if (['png','jpg','jpeg','gif','bmp','tif','tiff','heic','webp'].includes(ext)) return <ImgIcon/>;
  if (['txt','md','log','json','xml','yml','yaml'].includes(ext)) return <TxtIcon/>;

  return <FileIcon/>;
};
