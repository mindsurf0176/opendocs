import JSZip from 'jszip';
import { inspectXlsxPreservedFeatures } from './xlsxInPlace';

export type PackagedOfficeFormat = 'docx' | 'hwpx' | 'pptx' | 'xlsx';

/**
 * Inspects a packaged Office/Hangul archive (.docx / .hwpx / .pptx / .xlsx) and lists
 * original layout/formatting features that a model-rebuild save cannot faithfully preserve.
 */
export async function inspectOfficePreservedFeatures(
  format: PackagedOfficeFormat,
  bytes: Uint8Array,
): Promise<string[]> {
  if (format === 'xlsx') {
    return inspectXlsxPreservedFeatures(bytes);
  }

  const features = new Set<string>();
  try {
    const zip = await JSZip.loadAsync(bytes);
    const names = Object.keys(zip.files).filter((k) => !zip.files[k].dir);

    if (format === 'docx') {
      if (names.some((n) => /^word\/(theme|customXml)\//i.test(n))) {
        features.add('원본 스타일/테마');
      }
      if (
        names.some((n) =>
          /^word\/(header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/i.test(n),
        )
      ) {
        features.add('머리글/바닥글/각주/메모');
      }
      if (names.some((n) => /^word\/(charts|embeddings)\//i.test(n))) {
        features.add('도형/차트/임베디드 개체');
      }
      const docFile = zip.file('word/document.xml');
      if (docFile) {
        const xml = await docFile.async('string');
        const sectCount = (xml.match(/<w:sectPr\b/g) ?? []).length;
        if (sectCount > 1 || /<w:cols\b[^>]*w:num="(?:[2-9]|\d{2,})"/.test(xml)) {
          features.add('다중 섹션/단 레이아웃');
        }
        if (/<w:tcBorders\b|<w:tblBorders\b|<w:shd\b/.test(xml)) {
          features.add('표 테두리/음영');
        }
        if (/<w:drawing\b|<w:pict\b|<mc:AlternateContent\b/.test(xml)) {
          features.add('도형/이미지 배치');
        }
      }
    } else if (format === 'hwpx') {
      const sections = names.filter((n) => /^contents\/section\d+\.xml$/i.test(n));
      if (sections.length > 1) {
        features.add('다중 구역/용지 설정');
      }
      if (names.some((n) => /^contents\/settings\.xml$/i.test(n))) {
        features.add('문서 설정');
      }
      if (names.some((n) => /^bindata\//i.test(n))) {
        features.add('임베디드 이미지/개체');
      }
      const headerFile =
        zip.file('Contents/header.xml') ??
        zip.file(names.find((n) => /^contents\/header\.xml$/i.test(n)) ?? '');
      if (headerFile) {
        const hXml = await headerFile.async('string');
        if (/<hh:borderFills\b|<borderFills\b/.test(hXml)) {
          features.add('원본 스타일/테두리 정의');
        }
      }
      for (const sp of sections) {
        const xml = await zip.file(sp)!.async('string');
        if (/<hp:secPr\b|<secPr\b/.test(xml)) {
          features.add('용지/여백/구역 설정');
        }
        if (/<hp:tbl\b|<tbl\b/.test(xml)) {
          features.add('표 테두리/셀 서식');
        }
        if (/<hp:(header|footer|footNote|endNote)\b/.test(xml)) {
          features.add('머리글/바닥글/각주');
        }
      }
    } else if (format === 'pptx') {
      if (names.some((n) => /^ppt\/(slideMasters|slideLayouts|theme)\//i.test(n))) {
        features.add('슬라이드 마스터/레이아웃/테마');
      }
      if (names.some((n) => /^ppt\/(charts|diagrams|media)\//i.test(n))) {
        features.add('차트/도형/미디어');
      }
      const slides = names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n));
      for (const sp of slides) {
        const xml = await zip.file(sp)!.async('string');
        if (/<p:transition\b|<p:timing\b/.test(xml)) {
          features.add('애니메이션/전환 효과');
          break;
        }
      }
    }
  } catch {
    // Non-fatal; return whatever was detected
  }

  return Array.from(features);
}
