import { TestBed } from '@angular/core/testing';
import { App } from './app';

describe('App', () => {
  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [App],
    }).compileComponents();
  });

  it('should create the app', () => {
    const fixture = TestBed.createComponent(App);
    expect(fixture.componentInstance).toBeTruthy();
  });

  it('should render brand title', () => {
    const fixture = TestBed.createComponent(App);
    fixture.detectChanges();
    const compiled = fixture.nativeElement as HTMLElement;
    expect(compiled.textContent).toContain('Checador → ERP');
    expect(compiled.textContent).toContain('Guaymas Protein Company');
  });

  it('should show GPC logo in header', () => {
    const fixture = TestBed.createComponent(App);
    fixture.detectChanges();
    const logo = (fixture.nativeElement as HTMLElement).querySelector(
      'header img[alt="Guaymas Protein Company"]',
    ) as HTMLImageElement | null;
    expect(logo).toBeTruthy();
    expect(logo?.getAttribute('src')).toContain('gpc-logo-full.png');
  });
});
