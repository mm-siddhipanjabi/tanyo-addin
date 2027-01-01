import { ChangeDetectionStrategy, ChangeDetectorRef, Component, EventEmitter, Input, OnDestroy, OnInit, Output } from '@angular/core';
import { Subscription } from 'rxjs';
import { StoredSession } from '../../login/models/login.model';
import { CategoryOption } from '../../../core/models/category-option.model';
import { ProductCatalog } from '../../../core/models/product-catalog.model';
import { CategoryService } from '../../../core/services/category.service';
import { CatalogService } from '../../../core/services/catalog.service';
import { TenantImageService } from '../../../core/services/tenant-image.service';
import {
  ActiveCell,
  CategoryCellWatcherService,
  ProductRowDetails,
} from '../../../core/services/category-cell-watcher.service';
import { FinalPriceCalculatorService } from '../../../core/services/final-price-calculator.service';
import { ImageCellRowHeightService } from '../../../core/services/image-cell-row-height.service';

// Caps rendered model-number options so a large catalog never renders a huge
// list at once; the project has no cdk-virtual-scroll-viewport installed.
const MAX_VISIBLE_MODEL_OPTIONS = 50;

@Component({
  selector: 'app-dashboard',
  standalone: true,
  templateUrl: './dashboard.component.html',
  styleUrl: './dashboard.component.css',
  changeDetection: ChangeDetectionStrategy.OnPush,
})
export class DashboardComponent implements OnInit, OnDestroy {
  @Input({ required: true }) session!: StoredSession;
  @Output() createInquiry = new EventEmitter<void>();
  @Output() logout = new EventEmitter<void>();

  // Which row/column pair is currently focused in the worksheet; activeColumn
  // is null when neither the Category nor the Model Number column is selected.
  activeCategoryRow: number | null = null;
  activeColumn: 'category' | 'modelNumber' | null = null;
  categoryOptions: CategoryOption[] = [];
  isLoadingCategories = false;
  categoryLoadError = '';

  private activeCellSubscription?: Subscription;

  // Model-number search state for the active row's category. Read straight
  // from the row's Category cell (see CategoryCellWatcherService) rather than
  // kept in a map, so a row categorized earlier still resolves after the
  // task pane reloads or the row is revisited later.
  activeRowCategoryName: string | null = null;
  modelSearchTerm = '';
  modelNumberOptions: string[] = []; // filtered + capped, for rendering
  selectedModelNumber: string | null = null;
  isModelDropdownOpen = false;

  // Full set of model numbers for the active row's category; kept in memory
  // so typing in the search box filters without touching the catalog service.
  private categoryModelNumbers: string[] = [];

  constructor(
    private readonly categoryService: CategoryService,
    private readonly catalogService: CatalogService,
    private readonly categoryCellWatcher: CategoryCellWatcherService,
    private readonly tenantImageService: TenantImageService,
    private readonly finalPriceCalculator: FinalPriceCalculatorService,
    private readonly imageCellRowHeight: ImageCellRowHeightService,
    private readonly cdr: ChangeDetectorRef,
  ) {}

  ngOnInit(): void {
    this.categoryCellWatcher.start().catch((err) => console.error('Failed to watch category cells:', err));
    this.activeCellSubscription = this.categoryCellWatcher.activeCell$.subscribe((active) =>
      this.onActiveCategoryCellChanged(active),
    );
    this.finalPriceCalculator.start().catch((err) => console.error('Failed to watch final price cells:', err));
    this.imageCellRowHeight.start().catch((err) => console.error('Failed to watch image cell row height:', err));
  }

  ngOnDestroy(): void {
    this.activeCellSubscription?.unsubscribe();
    this.categoryCellWatcher.stop().catch((err) => console.error('Failed to stop category cell watcher:', err));
    this.finalPriceCalculator.stop().catch((err) => console.error('Failed to stop final price calculator:', err));
    this.imageCellRowHeight.stop().catch((err) => console.error('Failed to stop image cell row height watcher:', err));
  }

  onCreateInquiry(): void {
    this.createInquiry.emit();
  }

  onLogout(): void {
    this.logout.emit();
  }

  onCategorySelected(rowIndex: number, selectedValue: string): void {
    const chosen = this.categoryOptions.find((option) => option.value === selectedValue);
    if (!chosen) return;

    this.categoryCellWatcher
      .applyCategoryToCell(rowIndex, chosen.text)
      .catch((err) => console.error('Failed to write category to cell:', err));
  }

  onModelSearchTermChange(term: string): void {
    this.modelSearchTerm = term;
    this.selectedModelNumber = null;
    this.isModelDropdownOpen = true;
    this.updateModelOptions();
  }

  onModelSearchFocus(): void {
    this.isModelDropdownOpen = true;
    // Show the full list on focus rather than filtering by modelSearchTerm,
    // which still holds the previously picked value and would otherwise
    // match only that one item.
    this.modelNumberOptions = this.categoryModelNumbers.slice(0, MAX_VISIBLE_MODEL_OPTIONS);
  }

  onModelSearchBlur(): void {
    // Delayed so a click on a dropdown option (which also blurs the input)
    // still registers before the list is hidden.
    setTimeout(() => {
      this.isModelDropdownOpen = false;
      this.cdr.markForCheck();
    }, 150);
  }

  onModelNumberSelected(modelNumber: string): void {
    this.selectedModelNumber = modelNumber;
    this.modelSearchTerm = modelNumber;
    this.modelNumberOptions = [];
    this.isModelDropdownOpen = false;

    if (this.activeCategoryRow !== null) {
      this.categoryCellWatcher
        .applyModelNumberToCell(this.activeCategoryRow, modelNumber)
        .catch((err) => console.error('Failed to write model number to cell:', err));
    }

    if (this.activeCategoryRow !== null && this.activeRowCategoryName) {
      const [product] = this.catalogService.findByCategoryNameAndModel(this.activeRowCategoryName, modelNumber);
      if (product) {
        this.patchProductRow(this.activeCategoryRow, product);
      }
    }
  }

  // Downloads the product's picture (if the tenant's image config resolves
  // it) and writes it plus the row's text fields together. Never throws:
  // a failed image fetch (e.g. CORS) still leaves the text fields written.
  private async patchProductRow(rowIndex: number, product: ProductCatalog): Promise<void> {
    try {
      const imageBase64 = await this.tenantImageService.fetchImageAsBase64(product.productImage);
      await this.categoryCellWatcher.applyProductDetailsToRow(rowIndex, this.toRowDetails(product), imageBase64);
    } catch (err) {
      console.error('Failed to write product details to row:', err);
    }
  }

  // Maps a catalog product to the row's Size/Description/Rate text, with a
  // plain fallback wherever the API left a field blank.
  private toRowDetails(product: ProductCatalog): ProductRowDetails {
    const size = [product.width, product.height, product.depth].every((dimension) => dimension !== undefined)
      ? `${product.width}*${product.height}*${product.depth}`
      : '';

    return {
      productName: product.productTitle ?? '',
      size,
      description: product.description ?? product.productTitle ?? '',
      rate: product.salesPrice ?? '',
    };
  }

  private onActiveCategoryCellChanged(active: ActiveCell | null): void {
    this.activeCategoryRow = active?.rowIndex ?? null;
    this.activeColumn = active?.column ?? null;
    this.categoryOptions = [];
    this.categoryLoadError = '';
    this.activeRowCategoryName = null;
    this.resetModelSearch();

    if (active === null) {
      this.cdr.markForCheck();
      return;
    }

    if (active.column === 'modelNumber') {
      this.activeRowCategoryName = active.categoryText ?? null;
      if (this.activeRowCategoryName) {
        this.loadModelNumbersForCategoryName(this.activeRowCategoryName);
      }
      if (active.existingValue) {
        this.selectedModelNumber = active.existingValue;
        this.modelSearchTerm = active.existingValue;
      }
      this.cdr.markForCheck();
      return;
    }

    this.isLoadingCategories = true;
    this.cdr.markForCheck();

    this.categoryService.getAllCategories(this.session.loginUserToken).subscribe((options) => {
      this.isLoadingCategories = false;
      this.categoryOptions = options;
      this.categoryLoadError = options.length === 0 ? 'No categories available. Please try again.' : '';
      this.cdr.markForCheck();
    });
  }

  private loadModelNumbersForCategoryName(categoryName: string): void {
    const products = this.catalogService.getByCategoryName(categoryName);
    this.categoryModelNumbers = Array.from(new Set(products.map((product) => product.modelNo))).sort();
    this.updateModelOptions();
  }

  private resetModelSearch(): void {
    this.modelSearchTerm = '';
    this.selectedModelNumber = null;
    this.categoryModelNumbers = [];
    this.modelNumberOptions = [];
    this.isModelDropdownOpen = false;
  }

  private updateModelOptions(): void {
    const term = this.modelSearchTerm.trim().toLowerCase();
    const filtered = term
      ? this.categoryModelNumbers.filter((modelNumber) => modelNumber.toLowerCase().includes(term))
      : this.categoryModelNumbers;
    this.modelNumberOptions = filtered.slice(0, MAX_VISIBLE_MODEL_OPTIONS);
  }
}
