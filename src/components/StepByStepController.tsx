import React from 'react';
import {
  FastForward,
  FileSpreadsheet,
  Pause,
  Play,
  RotateCcw,
  Rows3,
  SkipBack,
  SkipForward,
  Square,
  StepForward,
} from 'lucide-react';
import type {
  LearningMode,
  LiveSolverSpeed,
  StepExecutionSessionRecord,
  StepSpeedPreset,
} from '../types/excel';
import {
  DELAY_PRESET_SECONDS,
  LEARNING_MODE_META,
  LIVE_SOLVER_SPEED_OPTIONS,
  SPEED_PRESET_LABELS,
} from '../services/StepExecutionEngine';

export interface LiveSolverControllerProps {
  status: 'idle' | 'running' | 'paused' | 'completed' | 'cancelled';
  speed: LiveSolverSpeed;
  currentStepIndex: number;
  totalSteps: number;
  elapsedMs: number;
  disabled?: boolean;
  onChangeSpeed: (speed: LiveSolverSpeed) => void;
  onPlay: () => void;
  onPause: () => void;
  onStepForward: () => void;
  onRestart: () => void;
}

interface FullControllerProps {
  variant?: 'full';
  status: StepExecutionSessionRecord['status'];
  learningMode: LearningMode;
  onChangeLearningMode: (mode: LearningMode) => void;
  speedPreset: StepSpeedPreset;
  onChangeSpeedPreset: (preset: StepSpeedPreset) => void;
  customDelayMs: number;
  onChangeCustomDelayMs: (ms: number) => void;
  canStepPrev: boolean;
  canStepNext: boolean;
  hasPending: boolean;
  waitingForPracticeAttempt?: boolean;
  onStart: () => void;
  onPause: () => void;
  onResume: () => void;
  onStop: () => void;
  onRestart: () => void;
  onPrevStep: () => void;
  onNextStep: () => void;
  onExecuteOneCell: () => void;
  onExecuteOneRow: () => void;
  onExecuteOneSheet: () => void;
  onCompleteAll: () => void;
}

interface LiveSolverVariantProps {
  variant: 'live-solver';
  liveSolver: LiveSolverControllerProps;
}

type StepByStepControllerProps = FullControllerProps | LiveSolverVariantProps;

const SPEED_OPTIONS: StepSpeedPreset[] = ['very-slow', 'slow', 'normal', 'fast', 'instant', 'custom'];
const LEARNING_MODES: LearningMode[] = [
  'watch-and-learn',
  'guided-learning',
  'independent-practice',
  'exam-solver',
  'formula-deep-dive',
];

export const StepByStepController: React.FC<StepByStepControllerProps> = (props) => {
  if (props.variant === 'live-solver') {
    const {
      status,
      speed,
      currentStepIndex,
      totalSteps,
      elapsedMs,
      disabled = false,
      onChangeSpeed,
      onPlay,
      onPause,
      onStepForward,
      onRestart,
    } = props.liveSolver;

    const isRunning = status === 'running';
    const hasSteps = totalSteps > 0;
    const isCompleted = status === 'completed';

    return (
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {isRunning ? (
            <button
              type="button"
              onClick={onPause}
              disabled={disabled}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-amber-600 text-white text-xs font-medium hover:bg-amber-700 disabled:opacity-40 transition-colors whitespace-nowrap shrink-0"
            >
              <Pause className="w-3.5 h-3.5" />
              Pause
            </button>
          ) : (
            <button
              type="button"
              onClick={onPlay}
              disabled={disabled || !hasSteps}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-40 transition-colors whitespace-nowrap shrink-0"
            >
              <Play className="w-3.5 h-3.5" />
              {status === 'paused' ? 'Resume' : isCompleted ? 'Replay' : 'Play'}
            </button>
          )}

          <button
            type="button"
            onClick={onStepForward}
            disabled={disabled || !hasSteps || currentStepIndex >= totalSteps || isRunning}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40 transition-colors whitespace-nowrap shrink-0"
          >
            <SkipForward className="w-3.5 h-3.5" />
            Step Forward
          </button>

          <button
            type="button"
            onClick={onRestart}
            disabled={disabled || !hasSteps}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40 transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Restart
          </button>

          <span className="hidden sm:inline-flex items-center gap-1.5 text-xs font-mono text-slate-500 dark:text-slate-400 tabular-nums ml-2">
            <span>
              Step {Math.min(currentStepIndex, totalSteps)} / {totalSteps}
            </span>
            <span aria-hidden="true">·</span>
            <span>{(elapsedMs / 1000).toFixed(1)}s</span>
          </span>
        </div>

        <div className="flex items-center gap-1 p-1 rounded-lg bg-slate-100 dark:bg-slate-950 border border-slate-200 dark:border-slate-800">
          {LIVE_SOLVER_SPEED_OPTIONS.map((opt) => {
            const active = speed === opt.value;
            return (
              <button
                key={String(opt.value)}
                type="button"
                onClick={() => onChangeSpeed(opt.value)}
                className={`px-2.5 py-1 rounded-md text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  active
                    ? 'bg-white dark:bg-slate-800 text-emerald-700 dark:text-emerald-300 shadow-xs'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100'
                }`}
              >
                {opt.label}
              </button>
            );
          })}
        </div>
      </div>
    );
  }

  const {
    status,
    learningMode,
    onChangeLearningMode,
    speedPreset,
    onChangeSpeedPreset,
    customDelayMs,
    onChangeCustomDelayMs,
    canStepPrev,
    canStepNext,
    hasPending,
    waitingForPracticeAttempt,
    onStart,
    onPause,
    onResume,
    onStop,
    onRestart,
    onPrevStep,
    onNextStep,
    onExecuteOneCell,
    onExecuteOneRow,
    onExecuteOneSheet,
    onCompleteAll,
  } = props;

  const isRunning = status === 'running';
  const isPaused = status === 'paused';
  const customSeconds = Math.round((customDelayMs / 1000) * 10) / 10;

  return (
    <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4 space-y-4">
      {/* Row 1: Learning Modes + Speed Controls */}
      <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
        <div className="space-y-1.5 flex-1 min-w-0">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold text-slate-700 dark:text-slate-300">
              Learning & Execution Mode
            </span>
            <span className="text-[11px] text-slate-500 dark:text-slate-400 truncate hidden sm:inline">
              {LEARNING_MODE_META[learningMode].description}
            </span>
          </div>
          <div className="flex flex-wrap gap-1.5">
            {LEARNING_MODES.map((mode) => {
              const active = learningMode === mode;
              return (
                <button
                  key={mode}
                  type="button"
                  onClick={() => onChangeLearningMode(mode)}
                  className={`px-2.5 py-1.5 rounded-lg text-xs font-medium transition-colors whitespace-nowrap ${
                    active
                      ? 'bg-emerald-600 text-white'
                      : 'border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                >
                  {LEARNING_MODE_META[mode].shortLabel}
                </button>
              );
            })}
          </div>
        </div>

        <div className="flex flex-wrap items-end gap-3 shrink-0">
          <div className="space-y-1">
            <label
              htmlFor="step-speed-preset"
              className="block text-[11px] font-medium text-slate-500 dark:text-slate-400"
            >
              Speed Preset
            </label>
            <select
              id="step-speed-preset"
              value={speedPreset}
              onChange={(e) => onChangeSpeedPreset(e.target.value as StepSpeedPreset)}
              className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-950 text-xs text-slate-800 dark:text-slate-200"
            >
              {SPEED_OPTIONS.map((opt) => (
                <option key={opt} value={opt}>
                  {SPEED_PRESET_LABELS[opt]}
                </option>
              ))}
            </select>
          </div>

          <div className="space-y-1">
            <span className="block text-[11px] font-medium text-slate-500 dark:text-slate-400">
              Step Delay
            </span>
            <div className="flex flex-wrap items-center gap-1">
              {DELAY_PRESET_SECONDS.map((sec) => {
                const ms = sec * 1000;
                const active = speedPreset === 'custom' && Math.abs(customDelayMs - ms) < 50;
                return (
                  <button
                    key={sec}
                    type="button"
                    onClick={() => {
                      onChangeSpeedPreset('custom');
                      onChangeCustomDelayMs(ms);
                    }}
                    className={`px-2 py-1 rounded text-[11px] font-mono tabular-nums transition-colors ${
                      active
                        ? 'bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 font-semibold'
                        : 'border border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    {sec}s
                  </button>
                );
              })}
              <div className="flex items-center gap-1 ml-1">
                <input
                  type="number"
                  aria-label="Custom step delay in seconds"
                  min={0}
                  max={60}
                  step={0.5}
                  value={customSeconds}
                  onChange={(e) => {
                    const num = Math.max(0, Math.min(60, Number(e.target.value) || 0));
                    onChangeSpeedPreset('custom');
                    onChangeCustomDelayMs(Math.round(num * 1000));
                  }}
                  className="w-14 px-1.5 py-1 rounded border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-950 font-mono text-[11px] text-slate-800 dark:text-slate-200 tabular-nums"
                />
                <span className="text-[11px] text-slate-400">s</span>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Row 2: Transport & Granular Execution Controls */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {!isRunning && !isPaused && (
            <button
              type="button"
              onClick={onStart}
              disabled={!hasPending}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-40 transition-colors"
            >
              <Play className="w-3.5 h-3.5" />
              Start Autonomous Run
            </button>
          )}

          {isRunning && (
            <button
              type="button"
              onClick={onPause}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-amber-600 text-white text-xs font-medium hover:bg-amber-700 transition-colors"
            >
              <Pause className="w-3.5 h-3.5" />
              Pause
            </button>
          )}

          {isPaused && (
            <button
              type="button"
              onClick={onResume}
              disabled={!hasPending}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-40 transition-colors"
            >
              <Play className="w-3.5 h-3.5" />
              {waitingForPracticeAttempt ? 'Resume Tutor' : 'Resume'}
            </button>
          )}

          <button
            type="button"
            onClick={onStop}
            disabled={!isRunning && !isPaused}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
          >
            <Square className="w-3.5 h-3.5" />
            Stop
          </button>

          <button
            type="button"
            onClick={onRestart}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Restart
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={onPrevStep}
            disabled={!canStepPrev || isRunning}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
          >
            <SkipBack className="w-3.5 h-3.5" />
            Previous Step
          </button>

          <button
            type="button"
            onClick={onNextStep}
            disabled={!canStepNext || isRunning}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
          >
            Next Step
            <SkipForward className="w-3.5 h-3.5" />
          </button>

          <button
            type="button"
            onClick={onExecuteOneCell}
            disabled={!canStepNext || isRunning}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
            title="Execute exactly one cell operation"
          >
            <StepForward className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
            One Cell
          </button>

          <button
            type="button"
            onClick={onExecuteOneRow}
            disabled={!canStepNext || isRunning}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
            title="Execute remaining operations for the active row"
          >
            <Rows3 className="w-3.5 h-3.5 text-sky-600 dark:text-sky-400" />
            One Row
          </button>

          <button
            type="button"
            onClick={onExecuteOneSheet}
            disabled={!canStepNext || isRunning}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 disabled:opacity-40"
            title="Execute all operations in the current worksheet"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-violet-600 dark:text-violet-400" />
            One Worksheet
          </button>

          <button
            type="button"
            onClick={onCompleteAll}
            disabled={!hasPending || isRunning}
            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-xs font-medium hover:opacity-90 disabled:opacity-40"
          >
            <FastForward className="w-3.5 h-3.5" />
            Complete Automatically
          </button>
        </div>
      </div>
    </div>
  );
};
