namespace EXLSXS.Host;

internal enum AddInRegistrationMode
{
    ForceEnabled,

    /// <summary>更新直後。LoadBehavior は利用者の設定を保ち、Excel が付けた使用不可の記録だけを外す。</summary>
    AfterUpdate,

    PreserveLoadBehavior
}
