import {
  Sheet,
  Part,
  PlacedPart,
  SheetLayout,
  SheetNestingResult,
  LinearPart,
  CutPart,
  StockLayout,
  LinearNestingResult,
  RotationOption,
  Material,
} from '../types';

export const getMaterialDensity = async (
  materialGrade: string
): Promise<{ density: number | null; sources: any[] | undefined }> => {
  // Basic check for common materials to avoid unnecessary API calls
  const upperGrade = materialGrade.toUpperCase();
  if (upperGrade.includes('MS') || upperGrade.includes('MILD STEEL')) {
    return { density: 7850, sources: [] };
  }
  if (upperGrade.includes('SS') || upperGrade.includes('STAINLESS')) {
    return { density: 8000, sources: [] };
  }
  if (upperGrade.includes('AL') || upperGrade.includes('ALUMINIUM')) {
    return { density: 2700, sources: [] };
  }

  try {
    const response = await fetch('/api/gemini/material-density', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ materialGrade }),
    });

    const data = await response.json();
    if (!response.ok) {
      throw new Error(data?.error || `Request failed with status ${response.status}`);
    }

    if (typeof data.density === 'number' && data.density > 0) {
      return { density: data.density, sources: data.sources };
    }

    return { density: null, sources: data.sources };
  } catch (error) {
    console.error(`Error fetching material density for ${materialGrade}:`, error);
    return { density: null, sources: undefined };
  }
};

interface SheetNestingAIResponse {
  layouts: {
    placedParts: {
      originalId: number;
      x: number;
      y: number;
      rotated: boolean;
    }[];
  }[];
  unplacedParts: {
    originalId: number;
    quantity: number;
  }[];
}

export const performSheetNestingWithAI = async (
  availableSheets: Sheet[],
  parts: Part[],
  partToPartDist: number,
  partToSheetDist: number,
  rotation: RotationOption,
  material: Material
): Promise<SheetNestingResult> => {
  let remainingPartsToNest = [...parts];
  const allLayouts: SheetLayout[] = [];

  for (const sheetDef of availableSheets) {
    if (remainingPartsToNest.length === 0) break;

    const partsForThisRun = remainingPartsToNest.filter(
      (p) =>
        (p.length + 2 * partToSheetDist <= sheetDef.length &&
          p.width + 2 * partToSheetDist <= sheetDef.width) ||
        (rotation !== RotationOption.NONE &&
          p.width + 2 * partToSheetDist <= sheetDef.length &&
          p.length + 2 * partToSheetDist <= sheetDef.width)
    );

    if (partsForThisRun.length === 0) continue;

    const partsForPrompt = partsForThisRun.map((p) => ({
      partName: p.name,
      originalId: p.originalId,
      length: p.length,
      width: p.width,
      quantity: p.quantity,
    }));

    try {
      const response = await fetch('/api/gemini/sheet-nesting', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sheetDef: { length: sheetDef.length, width: sheetDef.width },
          partsForPrompt,
          partToPartDist,
          partToSheetDist,
          rotation,
        }),
      });

      const aiResult: SheetNestingAIResponse & { error?: string } = await response.json();
      if (!response.ok) {
        throw new Error(aiResult?.error || `Request failed with status ${response.status}`);
      }

      if (aiResult.layouts && aiResult.layouts.length > 0) {
        const layoutsFromRun: SheetLayout[] = aiResult.layouts.map((aiLayout) => {
          const placedParts: PlacedPart[] = aiLayout.placedParts
            .map((p) => {
              const partInfo = parts.find((part) => part.originalId === p.originalId);
              if (!partInfo) {
                return null;
              }
              return {
                ...partInfo,
                quantity: 1,
                id: partInfo.id * 1000 + Math.random(),
                originalId: p.originalId,
                x: p.x,
                y: p.y,
                rotated: p.rotated,
              };
            })
            .filter((p): p is PlacedPart => p !== null);

          const sheetArea = sheetDef.length * sheetDef.width;
          const usedArea = placedParts.reduce((acc, p) => acc + p.length * p.width, 0);
          const wasteArea = sheetArea - usedArea;
          const wastePercentage = sheetArea > 0 ? (wasteArea / sheetArea) * 100 : 0;
          const volumeToWeight = (area: number) =>
            ((area / 1_000_000) * sheetDef.thickness * material.density) / 1000;
          const usedWeight = volumeToWeight(usedArea);
          const wasteWeight = volumeToWeight(wasteArea);

          return {
            sheet: sheetDef,
            sheetIndex: 0,
            placedParts,
            usedArea,
            wasteArea,
            wastePercentage,
            usedWeight,
            wasteWeight,
          };
        });
        allLayouts.push(...layoutsFromRun);
      }

      const unplacedFromAi = new Map(
        (aiResult.unplacedParts ?? []).map((p) => [p.originalId, p.quantity])
      );

      const nextRemainingParts: Part[] = [];
      const partsNotAttempted = remainingPartsToNest.filter(
        (p) => !partsForThisRun.some((pfts) => pfts.originalId === p.originalId)
      );
      nextRemainingParts.push(...partsNotAttempted);

      for (const part of partsForThisRun) {
        if (unplacedFromAi.has(part.originalId)) {
          const unplacedQty = unplacedFromAi.get(part.originalId)!;
          if (unplacedQty > 0) {
            nextRemainingParts.push({ ...part, quantity: unplacedQty });
          }
        }
      }
      remainingPartsToNest = nextRemainingParts;
    } catch (error) {
      console.error(`AI Sheet Nesting Error for sheet type ${sheetDef.id}:`, error);
    }
  }

  const totalSheetsUsed: { [key: string]: number } = {};
  allLayouts.forEach((layout) => {
    const key = `${layout.sheet.length}x${layout.sheet.width}x${layout.sheet.thickness}-${layout.sheet.grade}`;
    totalSheetsUsed[key] = (totalSheetsUsed[key] || 0) + 1;
  });

  const totalSheetArea = allLayouts.reduce((acc, l) => acc + l.sheet.length * l.sheet.width, 0);
  const totalUsedArea = allLayouts.reduce((acc, l) => acc + l.usedArea, 0);
  const totalWasteWeight = allLayouts.reduce((acc, l) => acc + l.wasteWeight, 0);
  const totalUsedWeight = allLayouts.reduce((acc, l) => acc + l.usedWeight, 0);
  const totalWastePercentage =
    totalSheetArea > 0 ? ((totalSheetArea - totalUsedArea) / totalSheetArea) * 100 : 0;

  return {
    layouts: allLayouts.map((l, i) => ({ ...l, sheetIndex: i + 1 })),
    unplacedParts: remainingPartsToNest,
    totalSheetsUsed,
    totalUsedWeight,
    totalWasteWeight,
    totalWastePercentage,
    totalUsedArea,
    totalSheetArea,
  };
};

interface LinearNestingAIResponse {
  layouts: {
    cuts: number[];
  }[];
  unplacedParts: {
    length: number;
    quantity: number;
  }[];
}

export const performLinearNestingWithAI = async (
  stockLength: number,
  parts: LinearPart[]
): Promise<LinearNestingResult> => {
  const partsForPrompt = parts.map((p) => ({
    length: p.length,
    quantity: p.quantity,
    effectiveLength: p.effectiveLength,
  }));

  try {
    const response = await fetch('/api/gemini/linear-nesting', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ stockLength, partsForPrompt }),
    });

    const aiResult: LinearNestingAIResponse & { error?: string } = await response.json();
    if (!response.ok) {
      throw new Error(aiResult?.error || `Request failed with status ${response.status}`);
    }

    const partInstanceCounters = new Map<number, number>();
    const layouts: StockLayout[] = (aiResult.layouts ?? []).map((aiLayout, index) => {
      const cuts: CutPart[] = (aiLayout.cuts || []).map((cutLength) => {
        const originalPart = parts.find((p) => p.effectiveLength === cutLength);
        const partId = originalPart?.id ?? -1;

        const instanceIndex = partInstanceCounters.get(partId) || 0;
        partInstanceCounters.set(partId, instanceIndex + 1);

        return {
          id: partId,
          length: originalPart?.length ?? cutLength,
          effectiveLength: cutLength,
          instanceId: `${partId}-${instanceIndex}`,
          rawMaterial: originalPart?.rawMaterial ?? 'unknown',
        };
      });

      const usedLength = cuts.reduce((sum, cut) => sum + cut.effectiveLength, 0);
      const wasteLength = stockLength - usedLength;
      const wastePercentage = stockLength > 0 ? (wasteLength / stockLength) * 100 : 0;

      return {
        stockIndex: index + 1,
        stockLength,
        cuts,
        usedLength,
        wasteLength,
        wastePercentage,
        rawMaterial: cuts[0]?.rawMaterial ?? 'unknown',
      };
    });

    const unplacedParts: LinearPart[] = (aiResult.unplacedParts ?? []).map((p) => {
      const originalPart = parts.find((part) => part.length === p.length);
      if (!originalPart) {
        return {
          id: -1,
          length: p.length,
          quantity: p.quantity,
          effectiveLength: p.length,
          rawMaterial: 'unknown',
        };
      }
      return {
        ...originalPart,
        quantity: p.quantity,
      };
    });

    const totalWaste = layouts.reduce((sum, l) => sum + l.wasteLength, 0);
    const totalStockLength = layouts.length * stockLength;
    const totalWastePercentage = totalStockLength > 0 ? (totalWaste / totalStockLength) * 100 : 0;

    return {
      layouts,
      unplacedParts,
      totalStockUsed: layouts.length,
      totalWaste,
      totalWastePercentage,
    };
  } catch (error) {
    console.error('AI Linear Nesting Error:', error);
    return {
      layouts: [],
      unplacedParts: parts,
      totalStockUsed: 0,
      totalWaste: 0,
      totalWastePercentage: 100,
    };
  }
};
