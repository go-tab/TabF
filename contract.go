package tabf

// Format 是插件声明的输入/输出格式标识。
type Format string

const (
	FormatUniver Format = "univer"
	FormatXLSX   Format = "xlsx"
)

// Direction 是插件支持的转换方向。
type Direction string

const (
	DirectionDecode Direction = "decode"
	DirectionEncode Direction = "encode"
)

// Capability 是能力分层标识。插件在 Descriptor 中声明，调用方可据此协商。
type Capability string

const (
	CapValues            Capability = "L0-values"
	CapLayout            Capability = "L1-layout"
	CapStyle             Capability = "L2-style"
	CapConditionalFormat Capability = "L2-conditional-format"
	CapNumberFormat      Capability = "L3-number-format"
	CapRichContent       Capability = "L4-rich-content"
	CapStructure         Capability = "L5-structure"
	CapHeavyObjects      Capability = "L6-heavy-objects"
)

// Capabilities 是插件能力集合。
type Capabilities []Capability

// Has 判断是否声明了某项能力。
func (c Capabilities) Has(capability Capability) bool {
	for _, item := range c {
		if item == capability {
			return true
		}
	}
	return false
}

// Options 控制一次转换。
// Plugin 用 "name@version" 同时限定解码与编码插件；跨格式转换只需指定一侧时，
// 用 DecoderPlugin / EncoderPlugin，它们优先于 Plugin。
type Options struct {
	Strict        bool
	Plugin        string
	DecoderPlugin string
	EncoderPlugin string
	SchemaVersion string
}

// LostItem 是一次转换中明确丢失或降级的语义。
type LostItem struct {
	Code   string `json:"code"`
	Path   string `json:"path"`
	Reason string `json:"reason"`
	Plugin string `json:"plugin,omitempty"`
}

// ConvertReport 汇总解码器与编码器产生的丢失项。
type ConvertReport struct {
	Items []LostItem `json:"items"`
}

// NewReport 返回空报告。
func NewReport() *ConvertReport {
	return &ConvertReport{}
}

// Add 追加一条丢失项。
func (r *ConvertReport) Add(code, path, reason string) {
	if r == nil {
		return
	}
	r.Items = append(r.Items, LostItem{Code: code, Path: path, Reason: reason})
}

// Merge 合并另一个报告。
func (r *ConvertReport) Merge(other *ConvertReport) {
	if r == nil || other == nil {
		return
	}
	r.Items = append(r.Items, other.Items...)
}

// HasCode 判断是否存在指定丢失码。
func (r *ConvertReport) HasCode(code string) bool {
	if r == nil {
		return false
	}
	for _, item := range r.Items {
		if item.Code == code {
			return true
		}
	}
	return false
}

// Len 返回丢失项数量。
func (r *ConvertReport) Len() int {
	if r == nil {
		return 0
	}
	return len(r.Items)
}
