import * as React from 'react';

export const ExpenseResponsiveStyles: React.FC = () => (
  <style>{`
    .hd-exp-stats-grid {
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 20px;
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
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 20px;
    }
    .hd-exp-detail-layout {
      display: grid;
      grid-template-columns: minmax(0, 1.55fr) minmax(270px, 0.9fr);
      gap: 18px;
      align-items: start;
    }
    .hd-exp-bill-layout {
      display: grid;
      grid-template-columns: minmax(230px, 300px) minmax(0, 1fr);
      gap: 16px;
      align-items: start;
    }
    .hd-exp-create-builder {
      display: grid;
      grid-template-columns: minmax(240px, 0.9fr) minmax(0, 1.4fr);
      gap: 16px;
    }
    .hd-exp-fields-2col {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 10px;
    }
    @media (max-width: 1200px) {
      .hd-exp-stats-grid {
        grid-template-columns: repeat(3, minmax(0, 1fr));
      }
      .hd-exp-detail-layout {
        grid-template-columns: 1fr;
      }
    }
    @media (max-width: 900px) {
      .hd-exp-summary-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }
      .hd-exp-bill-layout,
      .hd-exp-create-builder {
        grid-template-columns: 1fr;
      }
    }
    @media (max-width: 600px) {
      .hd-exp-stats-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }
      .hd-exp-summary-grid,
      .hd-exp-fields-2col {
        grid-template-columns: 1fr;
      }
    }
  `}</style>
);
