import React from 'react';
import { RadarLoadingOverlay } from './GlobalRadarLoadingModal';

export interface TargetRadarLoadingState {
  open: boolean;
  title: string;
  stageIndex?: 0 | 1 | 2;
  statusText?: string;
  percent: number;
  processedRows?: number;
  totalRows?: number;
  detailLabel?: string;
}

interface TargetRadarLoadingModalProps {
  state: TargetRadarLoadingState;
}

export const TargetRadarLoadingModal: React.FC<TargetRadarLoadingModalProps> = ({ state }) => {
  return (
    <RadarLoadingOverlay
      open={state.open}
      title={state.title || 'Memproses Data...'}
      percent={state.percent}
    />
  );
};
