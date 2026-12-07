export class CurrencyHelper {
  private static readonly USD_KEY = 'currencyRate_USD';
  private static readonly EUR_KEY = 'currencyRate_EUR';

  public static getUSDRate(): number {
    const saved = localStorage.getItem(this.USD_KEY);
    return saved ? Number(saved) : 83; // default rate
  }

  public static getEURRate(): number {
    const saved = localStorage.getItem(this.EUR_KEY);
    return saved ? Number(saved) : 90; // default rate
  }

  public static setUSDRate(rate: number): void {
    localStorage.setItem(this.USD_KEY, String(rate));
  }

  public static setEURRate(rate: number): void {
    localStorage.setItem(this.EUR_KEY, String(rate));
  }

  public static getINRAmount(value: number, currency: string): number {
    const upperCurr = (currency || 'INR').toUpperCase();
    if (upperCurr === 'INR') return value;
    if (upperCurr === 'USD') return value * this.getUSDRate();
    if (upperCurr === 'EUR') return value * this.getEURRate();
    return value;
  }
}
