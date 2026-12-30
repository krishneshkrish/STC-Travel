import * as React from 'react';

export const ExpenseResponsiveStyles: React.FC = () => (
  <style>{`
    .hd-exp-container {
      container-type: inline-size;
      width: 100%;
      min-width: 0;
    }
    .hd-exp-stats-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
      gap: 12px;
      margin-bottom: 20px;
    }
    @container (min-width: 960px) {
      .hd-exp-stats-grid {
        grid-template-columns: repeat(6, minmax(0, 1fr));
      }
    }
    @container (max-width: 959px) and (min-width: 560px) {
      .hd-exp-stats-grid {
        grid-template-columns: repeat(3, minmax(0, 1fr));
      }
    }
    @container (max-width: 559px) {
      .hd-exp-stats-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }
    }
    .hd-exp-stat-card {
      background-color: #ffffff;
      padding: 14px 16px;
      border-radius: 10px;
      border: 1px solid #e2e8f0;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      text-align: left;
      width: 100%;
      min-width: 0;
      cursor: pointer;
      transition: transform 0.12s ease, box-shadow 0.12s ease, border-color 0.12s ease;
      font-family: inherit;
    }
    .hd-exp-stat-card:hover {
      transform: translateY(-1px);
      box-shadow: 0 4px 10px rgba(15, 23, 42, 0.08);
      border-color: #94a3b8;
    }
    .hd-exp-stat-card:focus-visible {
      outline: 2px solid #2563eb;
      outline-offset: 2px;
    }
    .hd-exp-stat-card.hd-exp-stat-active {
      border-color: #2563eb;
      box-shadow: 0 0 0 2px rgba(37, 99, 235, 0.2), 0 4px 10px rgba(15, 23, 42, 0.06);
    }
    .hd-exp-stat-card.hd-exp-stat-approved {
      background-color: #f0fdf4;
      border: 1.5px solid #86efac;
    }
    .hd-exp-stat-card.hd-exp-stat-approved.hd-exp-stat-active {
      border-color: #16a34a;
      box-shadow: 0 0 0 2px rgba(22, 163, 74, 0.22);
    }
    .hd-exp-summary-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
      gap: 12px;
      margin-bottom: 20px;
    }
    .hd-exp-detail-layout {
      display: grid;
      grid-template-columns: 1fr;
      gap: 18px;
      align-items: start;
      min-width: 0;
    }
    @container (min-width: 1020px) {
      .hd-exp-detail-layout {
        grid-template-columns: minmax(0, 1.55fr) minmax(270px, 0.85fr);
      }
    }
    .hd-exp-bill-card {
      container-type: inline-size;
      min-width: 0;
      border-radius: 12px !important;
      border: 1px solid #e2e8f0 !important;
      box-shadow: 0 4px 16px rgba(15, 23, 42, 0.05) !important;
      transition: box-shadow 0.15s ease;
    }
    .hd-exp-bill-card:hover {
      box-shadow: 0 6px 20px rgba(15, 23, 42, 0.07) !important;
    }
    .hd-exp-detail-layout > * {
      min-width: 0;
    }
    .hd-exp-bill-layout {
      display: grid;
      grid-template-columns: 1fr;
      gap: 18px;
      align-items: start;
      min-width: 0;
    }
    @container (min-width: 640px) {
      .hd-exp-bill-layout {
        grid-template-columns: minmax(230px, 290px) minmax(0, 1fr);
      }
    }
    .hd-exp-create-builder {
      display: grid;
      grid-template-columns: 1fr;
      gap: 16px;
      min-width: 0;
    }
    @container (min-width: 820px) {
      .hd-exp-create-builder {
        grid-template-columns: minmax(240px, 0.9fr) minmax(0, 1.4fr);
      }
    }
    .hd-exp-fields-2col {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 12px;
      min-width: 0;
    }
    .hd-exp-fields-2col > * {
      min-width: 0;
      overflow-wrap: anywhere;
    }
    .hd-exp-bill-layout > *,
    .hd-exp-detail-layout > *,
    .hd-exp-create-builder > * {
      min-width: 0;
    }
  `}</style>
);
