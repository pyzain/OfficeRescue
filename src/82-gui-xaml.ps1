class BrandIcon {
    # 192 px PNG of the program icon (tools/make_icon.py builds it, the build script pastes it in)
    static [string] $Png64 = @'
@@ICON_PNG_B64@@
'@

    static [byte[]] Png() {
        return [Convert]::FromBase64String(([BrandIcon]::Png64 -replace '\s', ''))
    }

    # An .ico file that holds the PNG as its only picture (Windows Vista and newer read this).
    static [byte[]] Ico() {
        $png = [BrandIcon]::Png()
        $w = ([int]$png[16] * 16777216) + ([int]$png[17] * 65536) + ([int]$png[18] * 256) + [int]$png[19]
        $h = ([int]$png[20] * 16777216) + ([int]$png[21] * 65536) + ([int]$png[22] * 256) + [int]$png[23]
        $dw = 0
        $dh = 0
        if ($w -lt 256) { $dw = $w }
        if ($h -lt 256) { $dh = $h }
        $ms = New-Object System.IO.MemoryStream
        $bw = New-Object System.IO.BinaryWriter($ms)
        $bw.Write([uint16]0)
        $bw.Write([uint16]1)
        $bw.Write([uint16]1)
        $bw.Write([byte]$dw)
        $bw.Write([byte]$dh)
        $bw.Write([byte]0)
        $bw.Write([byte]0)
        $bw.Write([uint16]1)
        $bw.Write([uint16]32)
        $bw.Write([uint32]$png.Length)
        $bw.Write([uint32]22)
        $bw.Write($png)
        $bw.Flush()
        return $ms.ToArray()
    }
}

# All markup of the window. Colours are written out (no theme), only standard WPF controls are used.
class GuiXaml {
    static [string[]] Names() {
        return [string[]]@(
            'Logo', 'Tagline', 'AdminBadge', 'AdminText', 'VersionText',
            'HomePage', 'AdminWarn', 'AdminWarnText', 'ElevateBtn', 'ResumeBar', 'ResumeText', 'ResumeBtn', 'ResumeHide',
            'ActAuto', 'ActDiagnose', 'ActClean', 'ActInstall', 'ActVerify',
            'InstallCard', 'InstallHead', 'ProductRow', 'ProductBox', 'ProductNote', 'AppsEss', 'AppsAll', 'AppsNone', 'AppsPanel',
            'ExtrasRow', 'AddVisio', 'AddProject', 'LangRow', 'LangBox', 'ArchBox',
            'OptionsCard', 'MoreOptions', 'OptPreview', 'OptKeep', 'OptDeep', 'OptNoRestore', 'OptNoEscalate', 'OptSilent',
            'TemplatePanel', 'TemplateBox', 'TemplateBrowse',
            'HomeSummary', 'HomeStatus', 'ToolsBtn', 'DemoBtn', 'StartBtn',
            'RunPage', 'RightScroll', 'Banner', 'BannerTitle', 'BannerSub', 'LiveHead', 'LiveDetail', 'BeatLine',
            'StepsPanel', 'PlanCard', 'PlanText', 'ChoiceCard', 'ChoiceText',
            'TileElapsed', 'TileData', 'TileSpeed', 'TileSign',
            'NowText', 'NowBar', 'HintText', 'FixCard', 'FixHead', 'FixIntro', 'FixList', 'FixNote', 'FixBtn',
            'CausesPanel', 'FindingsPanel', 'LogExpander', 'LogBox',
            'StopBtn', 'ReportBtn', 'FolderBtn', 'CopyBtn', 'RestartBtn', 'AgainBtn', 'ForceBtn', 'NextBtn', 'BackBtn'
        )
    }

    static [string] Window() {
        return @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="OfficeRescue" Width="1020" Height="720" MinWidth="860" MinHeight="540"
        WindowStartupLocation="CenterScreen" Background="#F3F6F9"
        FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <SolidColorBrush x:Key="Ink" Color="#17212B"/>
    <SolidColorBrush x:Key="Muted" Color="#5B6B7B"/>
    <SolidColorBrush x:Key="Line" Color="#DCE3EA"/>
    <SolidColorBrush x:Key="Teal" Color="#0B7A78"/>
    <SolidColorBrush x:Key="Navy" Color="#0A1A30"/>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="{StaticResource Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="10"/>
      <Setter Property="Padding" Value="16"/>
    </Style>
    <Style x:Key="H2" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{StaticResource Ink}"/>
      <Setter Property="Margin" Value="0,0,0,10"/>
    </Style>
    <Style x:Key="Small" TargetType="TextBlock">
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Foreground" Value="{StaticResource Muted}"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="BtnBase" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="Background" Value="{StaticResource Teal}"/>
      <Setter Property="BorderBrush" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="16,8"/>
      <Setter Property="Margin" Value="6,2,0,2"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Bd" Property="Opacity" Value="0.88"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="Bd" Property="Opacity" Value="0.72"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="Bd" Property="Opacity" Value="0.4"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="BtnPrimary" TargetType="Button" BasedOn="{StaticResource BtnBase}"/>
    <Style x:Key="BtnGhost" TargetType="Button" BasedOn="{StaticResource BtnBase}">
      <Setter Property="Foreground" Value="{StaticResource Ink}"/>
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#C5D0DA"/>
    </Style>
    <Style x:Key="BtnDanger" TargetType="Button" BasedOn="{StaticResource BtnBase}">
      <Setter Property="Background" Value="#C73E31"/>
    </Style>
    <Style x:Key="BtnLink" TargetType="Button">
      <Setter Property="Foreground" Value="{StaticResource Teal}"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="10,0,0,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <TextBlock x:Name="Tx" Text="{TemplateBinding Content}" Foreground="{TemplateBinding Foreground}"/>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Tx" Property="TextDecorations" Value="Underline"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Choice" TargetType="RadioButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <Border x:Name="Bd" BorderBrush="{StaticResource Line}" BorderThickness="1" CornerRadius="8" Padding="12,10" Background="White" Margin="0,0,0,8">
              <Grid>
                <Grid.ColumnDefinitions>
                  <ColumnDefinition Width="Auto"/>
                  <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                <Ellipse x:Name="Dot" Width="16" Height="16" Stroke="#8FA1B3" StrokeThickness="2" Fill="White" VerticalAlignment="Top" Margin="0,2,10,0"/>
                <ContentPresenter Grid.Column="1"/>
              </Grid>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#0B7A78"/>
              </Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#0B7A78"/>
                <Setter TargetName="Bd" Property="Background" Value="#EAF6F5"/>
                <Setter TargetName="Dot" Property="Stroke" Value="#0B7A78"/>
                <Setter TargetName="Dot" Property="Fill" Value="#0B7A78"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid Background="#F3F6F9">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="{StaticResource Navy}" Padding="20,12">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <Image x:Name="Logo" Width="48" Height="48" Margin="0,0,14,0" RenderOptions.BitmapScalingMode="HighQuality"/>
        <StackPanel Grid.Column="1" VerticalAlignment="Center">
          <TextBlock Text="OfficeRescue" FontSize="22" FontWeight="Bold" Foreground="White"/>
          <TextBlock x:Name="Tagline" Text="Diagnose, clean and install Microsoft Office the official way" FontSize="12" Foreground="#A9C4D6"/>
        </StackPanel>
        <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
          <Border x:Name="AdminBadge" CornerRadius="10" Padding="10,3" Background="#1F6F5C" Margin="0,0,10,0">
            <TextBlock x:Name="AdminText" Text="Administrator" Foreground="White" FontSize="12" FontWeight="SemiBold"/>
          </Border>
          <TextBlock x:Name="VersionText" Foreground="#7FA3BC" FontSize="12" VerticalAlignment="Center"/>
        </StackPanel>
      </Grid>
    </Border>

    <Grid x:Name="HomePage" Grid.Row="1">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <StackPanel Grid.Row="0">
        <Border x:Name="AdminWarn" Visibility="Collapsed" Background="#FFF4DB" BorderBrush="#E7C36A" BorderThickness="0,0,0,1" Padding="20,8">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock x:Name="AdminWarnText" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="#6B4A00"/>
            <Button x:Name="ElevateBtn" Grid.Column="1" Content="Restart as administrator" Style="{StaticResource BtnGhost}"/>
          </Grid>
        </Border>
        <Border x:Name="ResumeBar" Visibility="Collapsed" Background="#E6F4EA" BorderBrush="#9BCBA6" BorderThickness="0,0,0,1" Padding="20,8">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock x:Name="ResumeText" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="#17462A" FontWeight="SemiBold"/>
            <Button x:Name="ResumeBtn" Grid.Column="1" Content="Continue" Style="{StaticResource BtnPrimary}"/>
            <Button x:Name="ResumeHide" Grid.Column="2" Content="Not now" Style="{StaticResource BtnGhost}"/>
          </Grid>
        </Border>
      </StackPanel>

      <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
        <Grid Margin="20,16,20,8">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*" MinWidth="300"/>
            <ColumnDefinition Width="16"/>
            <ColumnDefinition Width="1.2*" MinWidth="360"/>
          </Grid.ColumnDefinitions>

          <Border Grid.Column="0" Style="{StaticResource Card}" VerticalAlignment="Top">
            <StackPanel>
              <TextBlock Text="What do you want to do?" Style="{StaticResource H2}"/>
              <RadioButton x:Name="ActDiagnose" GroupName="act" IsChecked="True" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Step 1: Check and fix this PC" FontWeight="SemiBold"/>
                  <TextBlock Text="Start here. Finds what can stop Office from installing or working, and fixes it for you. Nothing is changed until you say yes." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActAuto" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Step 2: Fix Office for me" FontWeight="SemiBold"/>
                  <TextBlock Text="Removes a broken Office, installs it fresh and checks the result. Small Windows problems are fixed on the way." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActVerify" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Check and repair my Office" FontWeight="SemiBold"/>
                  <TextBlock Text="For an Office that is installed but crashes or will not open: checks the apps and offers Microsoft's own repair." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActInstall" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Install Office" FontWeight="SemiBold"/>
                  <TextBlock Text="Downloads and installs the apps you choose. Nothing is removed first." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActClean" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Remove Office" FontWeight="SemiBold"/>
                  <TextBlock Text="Removes Office and its leftovers the official way. Nothing is installed." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
            </StackPanel>
          </Border>

          <StackPanel Grid.Column="2">
            <Border x:Name="InstallCard" Style="{StaticResource Card}" Margin="0,0,0,12">
              <StackPanel>
                <TextBlock x:Name="InstallHead" Text="What to install" Style="{StaticResource H2}"/>
                <StackPanel x:Name="ProductRow">
                  <TextBlock Text="Product" Style="{StaticResource Small}" Margin="0,0,0,3"/>
                  <ComboBox x:Name="ProductBox" Padding="8,6"/>
                  <TextBlock x:Name="ProductNote" Style="{StaticResource Small}" Margin="0,3,0,12"/>
                </StackPanel>
                <Grid Margin="0,0,0,4">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Text="Apps" Style="{StaticResource Small}" VerticalAlignment="Center"/>
                  <StackPanel Grid.Column="1" Orientation="Horizontal">
                    <Button x:Name="AppsEss" Content="Word, Excel, PowerPoint" Style="{StaticResource BtnLink}"/>
                    <Button x:Name="AppsAll" Content="All" Style="{StaticResource BtnLink}"/>
                    <Button x:Name="AppsNone" Content="None" Style="{StaticResource BtnLink}"/>
                  </StackPanel>
                </Grid>
                <WrapPanel x:Name="AppsPanel"/>
                <StackPanel x:Name="ExtrasRow">
                  <TextBlock Text="Extra products (they need their own licence)" Style="{StaticResource Small}" Margin="0,10,0,3"/>
                  <WrapPanel>
                    <CheckBox x:Name="AddVisio" Content="Visio" Margin="0,2,18,2"/>
                    <CheckBox x:Name="AddProject" Content="Project" Margin="0,2,18,2"/>
                  </WrapPanel>
                </StackPanel>
                <StackPanel x:Name="LangRow">
                  <Grid Margin="0,12,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="12"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel>
                      <TextBlock Text="Language" Style="{StaticResource Small}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="LangBox" IsEditable="True" Padding="8,6"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Version" Style="{StaticResource Small}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="ArchBox" Padding="8,6"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Most people keep Same as Windows. For another language, pick it or type its code, such as fr-fr." Style="{StaticResource Small}" Margin="0,4,0,0" TextWrapping="Wrap"/>
                </StackPanel>
              </StackPanel>
            </Border>

            <Border x:Name="OptionsCard" Style="{StaticResource Card}">
              <Expander x:Name="MoreOptions" Header="More options" FontWeight="SemiBold" IsExpanded="False">
                <StackPanel Margin="0,10,0,0" TextElement.FontWeight="Normal">
                  <CheckBox x:Name="OptPreview" Content="Preview only: show what would happen, change nothing" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptKeep" Content="Keep the downloaded Office files (to install on a second PC)" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptDeep" Content="Deeper checks (slower: 90 days of events and a check of every Windows system file, often 10 minutes or more)" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptNoRestore" Content="Do not create a Windows restore point before Office is removed" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptNoEscalate" Content="Do not remove stubborn leftovers by hand (official removal only)" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptSilent" Content="Hide Microsoft's own setup window while installing" Margin="0,0,0,6"/>
                  <StackPanel x:Name="TemplatePanel" Margin="0,4,0,0">
                    <TextBlock Text="An Excel file this PC must open (optional): OfficeRescue makes sure the Office it installs can use the file's formulas, and stops before changing anything if it cannot" Style="{StaticResource Small}" Margin="0,0,0,3" TextWrapping="Wrap"/>
                    <Grid>
                      <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                      </Grid.ColumnDefinitions>
                      <TextBox x:Name="TemplateBox" Padding="6,5" VerticalContentAlignment="Center"/>
                      <Button x:Name="TemplateBrowse" Grid.Column="1" Content="Browse" Style="{StaticResource BtnGhost}" Padding="14,5"/>
                    </Grid>
                  </StackPanel>
                </StackPanel>
              </Expander>
            </Border>
          </StackPanel>
        </Grid>
      </ScrollViewer>

      <Border Grid.Row="2" Background="White" BorderBrush="{StaticResource Line}" BorderThickness="0,1,0,0" Padding="20,12">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
            <TextBlock x:Name="HomeSummary" TextWrapping="Wrap" Foreground="{StaticResource Ink}"/>
            <TextBlock x:Name="HomeStatus" Style="{StaticResource Small}" Margin="0,2,0,0"/>
          </StackPanel>
          <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
            <Button x:Name="ToolsBtn" Content="Tools" Style="{StaticResource BtnGhost}"/>
            <Button x:Name="DemoBtn" Content="Demo" Style="{StaticResource BtnGhost}"/>
            <Button x:Name="StartBtn" Content="Start" Style="{StaticResource BtnPrimary}" Padding="30,10" FontSize="15"/>
          </StackPanel>
        </Grid>
      </Border>
    </Grid>

    <Grid x:Name="RunPage" Grid.Row="1" Visibility="Collapsed">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <Border x:Name="Banner" Grid.Row="0" Background="#E8F1FA" Padding="20,14">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
            <TextBlock x:Name="BannerTitle" FontSize="20" FontWeight="Bold" Foreground="{StaticResource Ink}" TextWrapping="Wrap"/>
            <TextBlock x:Name="BannerSub" Margin="0,3,0,0" Foreground="{StaticResource Muted}" TextWrapping="Wrap"/>
          </StackPanel>
          <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
            <StackPanel Margin="0,0,14,0" VerticalAlignment="Center" MaxWidth="300">
              <TextBlock x:Name="LiveHead" FontSize="18" FontWeight="Bold" HorizontalAlignment="Right"/>
              <TextBlock x:Name="LiveDetail" FontSize="12" Foreground="{StaticResource Muted}" TextWrapping="Wrap" TextAlignment="Right"/>
            </StackPanel>
            <Canvas Width="200" Height="56" VerticalAlignment="Center" ClipToBounds="True">
              <Polyline x:Name="BeatLine" StrokeThickness="2.6" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
            </Canvas>
          </StackPanel>
        </Grid>
      </Border>

      <Grid Grid.Row="1" Margin="20,16,20,8">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="270"/>
          <ColumnDefinition Width="16"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <ScrollViewer Grid.Column="0" VerticalScrollBarVisibility="Auto">
          <StackPanel>
            <Border Style="{StaticResource Card}" Margin="0,0,0,12">
              <StackPanel>
                <TextBlock Text="Steps" Style="{StaticResource H2}"/>
                <StackPanel x:Name="StepsPanel"/>
              </StackPanel>
            </Border>
            <Border x:Name="PlanCard" Style="{StaticResource Card}" Visibility="Collapsed">
              <StackPanel>
                <TextBlock Text="This run" Style="{StaticResource H2}"/>
                <TextBlock x:Name="PlanText" Style="{StaticResource Small}"/>
              </StackPanel>
            </Border>
            <Border x:Name="ChoiceCard" Style="{StaticResource Card}" Visibility="Collapsed" Margin="0,12,0,0">
              <StackPanel>
                <TextBlock Text="Your options" Style="{StaticResource H2}"/>
                <TextBlock x:Name="ChoiceText" Style="{StaticResource Small}"/>
              </StackPanel>
            </Border>
          </StackPanel>
        </ScrollViewer>

        <ScrollViewer x:Name="RightScroll" Grid.Column="2" VerticalScrollBarVisibility="Auto">
          <StackPanel>
            <Grid Margin="0,0,0,12">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Border Grid.Column="0" Style="{StaticResource Card}" Padding="14,10" Margin="0,0,8,0">
                <StackPanel>
                  <TextBlock Text="Time so far" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileElapsed" FontSize="19" FontWeight="SemiBold" Text="0s"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="1" Style="{StaticResource Card}" Padding="14,10" Margin="0,0,8,0">
                <StackPanel>
                  <TextBlock Text="Data written" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileData" FontSize="19" FontWeight="SemiBold" Text="-"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="2" Style="{StaticResource Card}" Padding="14,10" Margin="0,0,8,0">
                <StackPanel>
                  <TextBlock Text="Speed" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileSpeed" FontSize="19" FontWeight="SemiBold" Text="-"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="3" Style="{StaticResource Card}" Padding="14,10">
                <StackPanel>
                  <TextBlock Text="Last sign of life" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileSign" FontSize="19" FontWeight="SemiBold" Text="-"/>
                </StackPanel>
              </Border>
            </Grid>

            <Border Style="{StaticResource Card}" Margin="0,0,0,12">
              <StackPanel>
                <TextBlock x:Name="NowText" FontWeight="SemiBold" TextWrapping="Wrap"/>
                <ProgressBar x:Name="NowBar" Height="8" Margin="0,8,0,8" Minimum="0" Maximum="100" Foreground="#0B7A78"/>
                <TextBlock x:Name="HintText" Style="{StaticResource Small}"/>
              </StackPanel>
            </Border>

            <Border x:Name="FixCard" Style="{StaticResource Card}" Margin="0,0,0,12" Visibility="Collapsed" BorderBrush="#0B7A78" BorderThickness="2">
              <StackPanel>
                <TextBlock x:Name="FixHead" Text="OfficeRescue can fix these for you" Style="{StaticResource H2}"/>
                <TextBlock x:Name="FixIntro" Style="{StaticResource Small}" TextWrapping="Wrap" Margin="0,0,0,10"/>
                <StackPanel x:Name="FixList"/>
                <TextBlock x:Name="FixNote" Style="{StaticResource Small}" TextWrapping="Wrap" Margin="0,4,0,10"/>
                <Button x:Name="FixBtn" Content="Fix the ticked problems" Style="{StaticResource BtnPrimary}" HorizontalAlignment="Left" Padding="22,9"/>
              </StackPanel>
            </Border>

            <StackPanel x:Name="CausesPanel"/>
            <StackPanel x:Name="FindingsPanel"/>

            <Border Style="{StaticResource Card}">
              <Expander x:Name="LogExpander" Header="Details: what the engine is doing" FontWeight="SemiBold">
                <TextBox x:Name="LogBox" IsReadOnly="True" FontFamily="Consolas" FontSize="12" FontWeight="Normal" Height="240" Margin="0,8,0,0" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap"/>
              </Expander>
            </Border>
          </StackPanel>
        </ScrollViewer>
      </Grid>

      <Border Grid.Row="2" Background="White" BorderBrush="{StaticResource Line}" BorderThickness="0,1,0,0" Padding="20,8,14,8">
        <WrapPanel HorizontalAlignment="Right">
          <Button x:Name="StopBtn" Content="Stop" Style="{StaticResource BtnDanger}"/>
          <Button x:Name="ReportBtn" Content="Open report" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="FolderBtn" Content="Reports folder" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="CopyBtn" Content="Copy summary" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="RestartBtn" Content="Restart Windows now" Style="{StaticResource BtnDanger}"/>
          <Button x:Name="AgainBtn" Content="Try again" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="ForceBtn" Content="Try anyway" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="NextBtn" Content="Next: Fix Office for me" Style="{StaticResource BtnPrimary}"/>
          <Button x:Name="BackBtn" Content="Back to start" Style="{StaticResource BtnPrimary}"/>
        </WrapPanel>
      </Border>
    </Grid>
  </Grid>
</Window>
'@
    }

    # Small pieces that are built per row. They carry no text; the window fills the text in from code,
    # so a "{" or "<" inside a message can never be taken for markup.
    static [string] Ns() { return 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"' }

    static [string] StepRow([string]$state) {
        $ns = [GuiXaml]::Ns()
        $icon = ''
        $weight = 'Normal'
        if ($state -eq 'start') { $weight = 'SemiBold' }
        switch ($state) {
            'ok' { $icon = '<Ellipse Fill="#1E8E4E"/><Path Data="M6,11.5 L9.6,15 L16.2,7.6" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round"/>' }
            'warn' { $icon = '<Ellipse Fill="#D98A00"/><Path Data="M11,6 L11,12.5" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/><Ellipse Width="2.8" Height="2.8" Fill="White" Margin="0,13,0,0" VerticalAlignment="Top" HorizontalAlignment="Center"/>' }
            'fail' { $icon = '<Ellipse Fill="#C73E31"/><Path Data="M7.3,7.3 L14.7,14.7 M14.7,7.3 L7.3,14.7" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
            'skip' { $icon = '<Ellipse Fill="#B8C4CF"/><Path Data="M6.5,11 L15.5,11" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
            'start' { $icon = '<Ellipse Stroke="#0B7A78" StrokeThickness="2.5" Fill="#EAF6F5"><Ellipse.Triggers><EventTrigger RoutedEvent="Loaded"><BeginStoryboard><Storyboard RepeatBehavior="Forever" AutoReverse="True"><DoubleAnimation Storyboard.TargetProperty="Opacity" From="1" To="0.3" Duration="0:0:0.7"/></Storyboard></BeginStoryboard></EventTrigger></Ellipse.Triggers></Ellipse><Ellipse Width="8" Height="8" Fill="#0B7A78"/>' }
            default { $icon = '<Ellipse Stroke="#B8C4CF" StrokeThickness="2" Fill="White"/>' }
        }
        return ('<Grid ' + $ns + ' Margin="0,0,0,12"><Grid.ColumnDefinitions><ColumnDefinition Width="32"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>' +
            '<Grid Width="22" Height="22" VerticalAlignment="Top">' + $icon + '</Grid>' +
            '<StackPanel Grid.Column="1"><TextBlock TextWrapping="Wrap" FontWeight="' + $weight + '"/><TextBlock FontSize="12" Foreground="#5B6B7B" TextWrapping="Wrap" Margin="0,1,0,0"/></StackPanel></Grid>')
    }

    # tone: info | warn | bad
    static [string] FindingCard([string]$tone) {
        $bg = '#E8F1FA'
        $bar = '#2F6FB0'
        if ($tone -eq 'warn') { $bg = '#FFF4DB'; $bar = '#D98A00' }
        if ($tone -eq 'bad') { $bg = '#FDECEA'; $bar = '#C73E31' }
        if ($tone -eq 'good') { $bg = '#E6F4EA'; $bar = '#1E8E4E' }
        return ('<Border ' + [GuiXaml]::Ns() + ' Background="' + $bg + '" BorderBrush="' + $bar + '" BorderThickness="4,0,0,0" CornerRadius="6" Padding="12,9" Margin="0,0,0,8">' +
            '<StackPanel><TextBlock FontWeight="SemiBold" TextWrapping="Wrap" Foreground="#17212B"/>' +
            '<TextBlock FontSize="12" Foreground="#44546A" TextWrapping="Wrap" Margin="0,3,0,0"/>' +
            '<TextBlock FontSize="12" Foreground="#17212B" TextWrapping="Wrap" Margin="0,3,0,0"/></StackPanel></Border>')
    }

    # One repair in the "can fix" list: a tick box with the title, what it does, and why and how long.
    static [string] FixRow() {
        return ('<CheckBox ' + [GuiXaml]::Ns() + ' Margin="0,0,0,12" VerticalContentAlignment="Top">' +
            '<StackPanel Margin="6,0,0,0"><TextBlock FontWeight="SemiBold" TextWrapping="Wrap" Foreground="#17212B"/>' +
            '<TextBlock FontSize="12" Foreground="#44546A" TextWrapping="Wrap" Margin="0,2,0,0"/>' +
            '<TextBlock FontSize="12" Foreground="#0B5F5E" TextWrapping="Wrap" Margin="0,2,0,0"/></StackPanel></CheckBox>')
    }

    static [string] CauseCard() {
        return ('<Border ' + [GuiXaml]::Ns() + ' Background="#FDECEA" BorderBrush="#E5A6A0" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,0,12">' +
            '<StackPanel><TextBlock FontSize="12" FontWeight="Bold" Foreground="#A03226"/>' +
            '<TextBlock FontSize="17" FontWeight="Bold" Foreground="#17212B" TextWrapping="Wrap" Margin="0,2,0,6"/>' +
            '<TextBlock Foreground="#17212B" TextWrapping="Wrap"/>' +
            '<TextBlock FontWeight="SemiBold" Foreground="#17212B" TextWrapping="Wrap" Margin="0,10,0,0"/>' +
            '<TextBlock Foreground="#A03226" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,8,0,0"/></StackPanel></Border>')
    }
}
